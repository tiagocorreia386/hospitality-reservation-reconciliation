#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Bulk reservations updater v9.3: Airbnb-format financials for all reservation IDs.

Clients_To_Run.csv has only Run, Client and Workbook. For each selected workbook,
Inputs!B5 is the stable Airbnb HOST and Inputs!B6 is the last verified LISTING.
Matching and full allocation reconciliation validate the entire batch BEFORE publishing.
All eligible export reservations for hosts selected in the CSV must map to exactly
one selected client workbook, except listings explicitly disabled in the CSV.
Existing Booking.com records are preserved. New Booking.com and direct
reservations are imported using exactly the existing Airbnb financial formulas. After a successful run,
generate a consolidated annual overview plus one monthly sheet per month.
Consolidated financial amounts come directly from every updated Summary tab.
"""
from __future__ import annotations
import argparse
import csv
import os
import re
import shutil
import sys
import subprocess
import tempfile
import zipfile
from collections import Counter,defaultdict
from datetime import datetime, date
from pathlib import Path
from types import SimpleNamespace
import airbnb_core_v8_5 as core

HOME=Path(__file__).resolve().parent
class ValidationError(Exception):
    def __init__(self, message, files=()):
        super().__init__(message)
        self.files = [(label, Path(path)) for label, path in files]


def issue(message, *files):
    raise ValidationError(message, files=files)


# Outputs are always named BASE_updated_YYYY-MM-DD.xlsx. A second run on the
# same date uses BASE_updated_r2_YYYY-MM-DD.xlsx (or r3, etc). The dated suffix
# is ALWAYS used for version selection; filesystem modification dates are ignored.
def versions_for(anchor):
    anchor=Path(anchor)
    pattern=re.compile(re.escape(anchor.stem)+r'_updated(?:_r([2-9][0-9]*))?_(\d{4}-\d{2}-\d{2})\.xlsx$', re.I)
    variants=[]
    for path in anchor.parent.glob('*.xlsx'):
        m=pattern.fullmatch(path.name)
        if not m:continue
        try:d=date.fromisoformat(m.group(2))
        except ValueError:continue
        variants.append((d,int(m.group(1) or 1),path))
    return variants


def latest_for(anchor):
    variants=versions_for(anchor)
    if variants:
        return max(variants, key=lambda x:(x[0],x[1]))[2]
    if not Path(anchor).is_file():
        issue(f'Missing original workbook and no dated updates found: {anchor}',
              ('Client workbook folder',Path(anchor).parent))
    return Path(anchor)


def destination_for(anchor, run_date):
    """Do not overwrite dated outputs, including a second run on the same day."""
    anchor=Path(anchor)
    prior=versions_for(anchor)
    newest=max((d for d,_,_ in prior),default=None)
    if newest and newest>run_date:
        issue(f'Found a workbook dated {newest} in {anchor.parent}; cannot create an earlier-dated version. Check the computer date or the workbook name.',
              ('Client workbook folder', anchor.parent))
    max_revision=max((r for d,r,_ in prior if d==run_date),default=0)
    revision=max_revision+1
    label='_updated' if revision==1 else f'_updated_r{revision}'
    return anchor.with_name(f'{anchor.stem}{label}_{run_date.isoformat()}.xlsx')


def norm(s):return core.key(s)

def load_selection(csv_path,root,include_disabled=False):
    """The CSV selects files ONLY; client identities come from Excel Inputs."""
    csv_path=Path(csv_path)
    if not csv_path.is_file():raise ValidationError(f'Client list not found: {csv_path}')
    with csv_path.open('r',encoding='utf-8-sig',newline='') as f:
        sample=f.read(2048);f.seek(0)
        delimiter=';' if sample.splitlines() and sample.splitlines()[0].count(';')>sample.splitlines()[0].count(',') else ','
        reader=csv.DictReader(f,delimiter=delimiter)
        required={'run','client','workbook'}
        found={norm(x):x for x in (reader.fieldnames or [])}
        if not required.issubset(found):
            raise ValidationError('Clients_To_Run.csv must contain Run, Client, Workbook headings.')
        selected=[];disabled=[];seen_names=set();seen_paths=set()
        for number,row in enumerate(reader,2):
            action=str(row.get(found['run']) or '').strip().casefold()
            enabled=action in ('yes','y','1','true','run')
            if not enabled and action not in ('no','n','0','false','skip',''):
                raise ValidationError(f'CSV row {number}: Run must be Yes or No, not {action!r}.')
            client=str(row.get(found['client']) or '').strip()
            relative=str(row.get(found['workbook']) or '').strip().replace('\\','/')
            if not enabled and (not client or not relative):
                continue  # An empty inactive row cannot identify an excluded listing.
            if not client or not relative:
                raise ValidationError(f'CSV row {number}: missing Client or Workbook.')
            pathname=Path(relative)
            if pathname.is_absolute() or pathname.suffix.lower()!='.xlsx':
                raise ValidationError(f'CSV row {number}: Workbook must be a relative .xlsx path.')
            resolved=(root/pathname).resolve()
            if not resolved.is_relative_to(root):
                raise ValidationError(f'CSV row {number}: Workbook is outside the client folder.')
            if not enabled:
                disabled.append({'client':client,'relative':pathname,'anchor':resolved})
                continue
            if not resolved.is_file() and not versions_for(resolved):
                raise ValidationError(f'CSV row {number}: missing workbook: {relative}')
            if client.casefold() in seen_names or resolved in seen_paths:
                raise ValidationError(f'CSV row {number}: duplicate Client or Workbook in selected rows.')
            seen_names.add(client.casefold());seen_paths.add(resolved)
            selected.append({'client':client,'relative':pathname,'anchor':resolved,'file':latest_for(resolved)})
    if not selected:raise ValidationError('No clients marked Yes in the client CSV.')
    return (selected,disabled) if include_disabled else selected

def find_export(source, source_path):
    """Accept exact duplicated rows, stop on conflicting reservation financials."""
    sh='Sheet1' if 'Sheet1' in source else next(iter(source))
    hrow,mapping=core.find_header(source[sh],('code','host','listing'))
    id_col=next(col for col,field in mapping.items() if field=='code')
    duplicates=defaultdict(list)
    for rn,values in source[sh]:
        if rn>hrow and values.get(id_col):
            duplicates[str(values[id_col]).strip().upper()].append((rn,values))
    keep={}
    for code,items in duplicates.items():
        if len(items)==1:keep[code]=items[0][0];continue
        # Links can vary between repeated exports; all other content must agree.
        comparable=[{k:v for k,v in d.items() if k!='P'} for _,d in items]
        if any(d!=comparable[0] for d in comparable[1:]):
            desc='; '.join(f'row {rn}: Earnings={d.get("I")}, Stay={d.get("J")}, Cleaning={d.get("K")}, Fee={d.get("L")}' for rn,d in items)
            issue(f'Conflicting reservation {code} in Airbnb export: {desc}.\n\nOpen the export, check the two Excel rows, correct or remove the wrong entry, SAVE and CLOSE the file, then Retry. No output has been saved.',('Airbnb reservations export',source_path))
        keep[code]=items[0][0]
    source[sh]=[(rn,values) for rn,values in source[sh] if rn<=hrow or
                not values.get(id_col) or rn==keep.get(str(values[id_col]).strip().upper())]
    records=core.table(source[sh],('code','host','listing'))
    exported_rows={str(values.get(id_col)).strip().upper():rn for rn,values in source[sh] if rn>hrow and values.get(id_col)}
    by_host=defaultdict(lambda:defaultdict(list))
    for r in records:
        r['_source_excel_row']=exported_rows.get(r['code'])
        # Reservation IDs are platform-independent. The same validated financial
        # fields and calculations apply to HM-prefixed, numeric and custom IDs.
        if not r['code'] or any(ord(ch) < 32 for ch in r['code']):
            raise ValidationError(f'Invalid reservation ID {r["code"]!r} in source row {r["_source_excel_row"]}.')
        if not r.get('host') or not r.get('listing'):
            raise ValidationError(f'Missing host/listing for reservation {r["code"]}.')
        by_host[norm(r['host'])][str(r['listing'])].append(r)
    return records,by_host

def resolve_listing(client,book,listing_groups):
    """Never guess a listing for a host with multiple listings in the export."""
    host=client['host'];saved=client['listing'];choices=listing_groups.get(norm(host),{})
    if not choices:
        return None,'No reservations in export',0,0
    old=core.table(book['Airbnb Data'])
    old_ids={str(r['code']).strip().upper() for r in old}
    overlaps={name:sum(r['code'] in old_ids for r in rows) for name,rows in choices.items()}
    matches={name:cnt for name,cnt in overlaps.items() if cnt}
    if len(matches)>1:
        issue(f'{client["client"]}: historical reservation IDs map to multiple listings for host {host}: {matches}. Correct Inputs or the Airbnb export.',('Client workbook',client['file']))
    if matches:
        listing=next(iter(matches));method=f'{matches[listing]} historical reservation IDs'
    elif len(choices)==1:
        listing=next(iter(choices));method='Only listing belonging to verified host'
    else:
        exact=[name for name in choices if norm(name)==norm(saved)]
        if len(exact)!=1:
            issue(f'{client["client"]}: host {host!r} has {len(choices)} listings, but Inputs!B6 contains {saved!r} and none matches. Available: {list(choices)}. Confirm which listing belongs to this workbook and correct Inputs!B6.',('Client workbook',client['file']))
        listing=exact[0];method='Exact listing name from Inputs!B6'
    return listing,method,len(choices),overlaps.get(listing,0)

def preflight(clients_root,selection_csv,export,month,year):
    selected,disabled=load_selection(selection_csv,clients_root,include_disabled=True)
    source=core.excel_rows(export)
    all_records,groups=find_export(source,export)
    if not all_records:raise ValidationError('The global export contains no reservations.')
    identities=set();entries=[]
    selected_hosts=Counter()
    for item in selected:
        book=core.excel_rows(item['file'])
        if not all(s in book for s in ('Inputs','Airbnb Data','Summary')):
            raise ValidationError(f'{item["client"]}: workbook lacks Inputs, Airbnb Data or Summary.')
        info=core.metadata(book)
        host=str(info.get('host') or '').strip();listing=str(info.get('listing') or '').strip()
        if not host or not listing:
            raise ValidationError(f'{item["client"]}: fill Inputs!B5 Host and Inputs!B6 Listing in {item["file"].name}.')
        item.update(host=host,listing=listing)
        item['_book']=book
        selected_hosts[norm(host)]+=1
    for item in selected:
        book=item.pop('_book')
        listing,method,n_listings,n_overlap=resolve_listing(item,book,groups)
        if listing is None:
            if selected_hosts[norm(item['host'])]>1:
                issue(f'{item["client"]}: no reservations found for multi-property host {item["host"]!r}. Check Inputs!B5 and the global export.',('Client workbook',item['file']),('Airbnb reservations export',export))
            model={'records':core.table(book['Airbnb Data']),'added':[],'activated':[],
                   'deferred':0,'tmt_warnings':[],'skipped_incomplete':{},'unchanged':True,
                   'listing_renamed':False}
            entries.append((item,item['listing'],method,0,0,model));continue
        identity=(norm(item['host']),norm(listing))
        if identity in identities:
            raise ValidationError(f'Two selected client workbooks map to the same host/listing: {item["host"]} / {listing}.')
        identities.add(identity)
        existing_ids={r['code'] for r in core.table(book['Airbnb Data'])}
        needed=('start','end','nights','earnings','stay','cleaning','host_fee','property_taxes')
        incomplete={}
        for rec in groups[norm(item['host'])][listing]:
            if rec['code'] in existing_ids:continue
            try:eligible=core.reservation_month(rec['start'],rec['end']) <= (year,month)
            except Exception as exc:
                issue(f'{item["client"]}: invalid dates for reservation {rec["code"]}: {exc}',('Airbnb reservations export',export))
            if not eligible:continue
            missing=[f for f in needed if rec.get(f) in (None,'')]
            if missing:incomplete[f"{rec['code']} (Excel row {rec.get('_source_excel_row','?')})"]=missing
        if incomplete:
            detail='; '.join(f'{code}: {", ".join(fields)}' for code,fields in list(incomplete.items())[:12])
            tax_guidance = ('\n\nThe impostos_propriedade / Property Taxes column is required by the existing '
                            'Airbnb-style tourist-tax calculation. VAT and TMT are not separate '
                            'required input columns. If no tourist tax applies, enter 0 explicitly; '
                            'do not leave the field blank.') if any('property_taxes' in fields for fields in incomplete.values()) else ''
            issue(f'{item["client"]}: new reservation data is incomplete: {detail}.'
                  f'{tax_guidance}\n\nCorrect the indicated rows in the reservations spreadsheet, SAVE and CLOSE it, then Retry. No clients have been updated.',
                  ('Reservations spreadsheet',export))
        local=source
        opts=SimpleNamespace(registry_host=item['host'],resolved_listing=listing,
            host=None,listing=None,through_month=month,through_year=year,
            vat_rate=None,commission_rate=None)
        try:
            model=core.prepare(book,local,opts,False)
        except Exception as e:
            raise ValidationError(f'{item["client"]}: reservation validation failed: {e}',files=[('Client workbook',item['file']),('Airbnb reservations export',export)]) from e
        model['skipped_incomplete']=incomplete
        model['unchanged']=not (model.get('added') or model.get('activated') or
                                model.get('listing_renamed'))
        entries.append((item,listing,method,n_listings,n_overlap,model))
    allocation=reconcile_allocations(entries,disabled,all_records,groups,export,selection_csv,month,year)
    print(f'ALLOCATION PASSED: {allocation["allocated"]} eligible reservations assigned to '
          f'{len(entries)} selected workbooks; {allocation["excluded"]} explicitly excluded '
          f'by CSV Run=No; {allocation["future"]} later than reporting cutoff.')
    return entries,len(all_records)


def _disabled_listing_identities(disabled, selected_hosts, groups, export, selection_csv):
    """Identify excluded listings safely; `No` is not a blanket host exclusion.

    A disabled client's old reservation IDs or exact listing name must identify
    its export listing. An ambiguous/unreadable disabled workbook cannot excuse
    unallocated reservations: these will still raise in the final reconciliation.
    """
    excluded={}
    for item in disabled:
        anchor=item['anchor']
        if not anchor.is_file() and not versions_for(anchor):
            continue
        try:
            book=core.excel_rows(latest_for(anchor))
            info=core.metadata(book)
            host=norm(info.get('host'))
            if host not in selected_hosts:
                continue
            choices=groups.get(host,{})
            if not choices:
                continue
            prior={r['code'] for r in core.table(book['Airbnb Data'])}
            overlaps={name:sum(r['code'] in prior for r in rows)
                      for name,rows in choices.items()}
            historical=[name for name,count in overlaps.items() if count]
            if len(historical)>1:
                issue(f'Disabled client {item["client"]}: historical reservation IDs point '
                      f'to multiple current listings: {historical}. Confirm the property '
                      f'identity in the workbook or CSV before continuing.',
                      ('Client workbook',latest_for(anchor)),
                      ('Airbnb reservations export',export),('Client list',selection_csv))
            if historical:
                name=historical[0]
            else:
                exact=[name for name in choices if norm(name)==norm(info.get('listing'))]
                if len(exact)!=1:
                    continue  # Cannot safely exempt any export listing.
                name=exact[0]
            identity=(host,norm(name))
            if identity in excluded:
                issue(f'Two disabled clients refer to the same listing: '
                      f'{excluded[identity]} and {item["client"]} ({name}).',
                      ('Client list',selection_csv))
            excluded[identity]=item['client']
        except ValidationError:
            raise
        except Exception:
            # An unreadable/invalid disabled workbook provides no trustworthy
            # evidence to exclude a listing, so unmatched reservations still fail.
            continue
    return excluded


def reconcile_allocations(entries,disabled,all_records,groups,export,selection_csv,month,year):
    """Require each eligible reservation of selected hosts to have ONE destination.

    Other hosts in the global export are outside this particular CSV run. A
    listing deliberately marked Run=No is excluded only when its identity can
    be proved by saved listing name or past reservation IDs, not by host alone.
    """
    selected_hosts={norm(item['host']) for item,*_ in entries}
    excluded=_disabled_listing_identities(disabled,selected_hosts,groups,export,selection_csv)
    assigned=defaultdict(set)
    for item,listing,method,n_listings,n_overlap,model in entries:
        if listing is None:
            continue
        records_in_model={r['code'] for r in model['records']}
        for reservation in groups[norm(item['host'])][listing]:
            code=reservation['code']
            row=reservation.get('_source_excel_row','?')
            try:
                eligible=core.reservation_month(reservation['start'],reservation['end'])<=(year,month)
            except Exception as exc:
                issue(f'Reservation {code} (Excel row {row}): cannot establish the '
                      f'reporting month: {exc}. Correct the export and Retry.',
                      ('Airbnb reservations export',export))
            if not eligible:
                continue
            assigned[code].add(item['client'])
            if code not in records_in_model:
                issue(f'Reservation {code} (Excel row {row}) matched {item["client"]} '
                      'but was not included in its output reservation data. '
                      'Check the reservation and Retry.',
                      ('Airbnb reservations export',export),('Client workbook',item['file']))
    missing=[];multiple=[];excluded_count=0;future=0;count=0
    for reservation in all_records:
        host=norm(reservation.get('host'))
        if host not in selected_hosts:
            continue  # Hosts that are not part of this CSV run are out of scope.
        code=reservation['code'];row=reservation.get('_source_excel_row','?')
        try:
            period=core.reservation_month(reservation['start'],reservation['end'])
        except Exception as exc:
            issue(f'Reservation {code} (Excel row {row}), host={reservation.get("host")!r}, '
                  f'listing={reservation.get("listing")!r}: invalid check-in/check-out: {exc}. '
                  'Correct the export and Retry.',('Airbnb reservations export',export))
        if period>(year,month):
            future+=1
            continue
        identity=(host,norm(reservation.get('listing')))
        owners=assigned.get(code,set())
        if identity in excluded:
            if owners:
                multiple.append((reservation,owners,excluded[identity]))
            else:
                excluded_count+=1
            continue
        if not owners:
            missing.append(reservation)
        elif len(owners)>1:
            multiple.append((reservation,owners,None))
        else:
            count+=1
    if missing or multiple:
        samples=[]
        for r in missing[:15]:
            samples.append(f'  • {r["code"]} | Excel row {r.get("_source_excel_row","?")} | '
                           f'Host: {r.get("host")} | Listing: {r.get("listing")}')
        for r,owners,skipped in multiple[:8]:
            suffix=f' / disabled client {skipped}' if skipped else ''
            samples.append(f'  • {r["code"]} | Excel row {r.get("_source_excel_row","?")} | '
                           f'Assigned to {", ".join(sorted(owners))}{suffix}')
        message=(f'RESERVATION ALLOCATION FAILED: {len(missing)} unallocated and '
                 f'{len(multiple)} multiply allocated/conflicting eligible reservation(s). '
                 f'No client workbook was updated.\n\n' + '\n'.join(samples))
        if len(missing)>15 or len(multiple)>8:
            message+='\n  • Additional problematic reservations were omitted from this preview.'
        message+=('\n\nCheck Host (Inputs!B5), Listing (Inputs!B6), the '
                  'Clients_To_Run.csv Run flags and the reservation source. '
                  'Save corrections and click Retry to recheck the whole batch.')
        issue(message,('Airbnb reservations export',export),('Client list',selection_csv))
    return {'allocated':count,'excluded':excluded_count,'future':future}


# ---------------------------------------------------------------------------
# Consolidated annual/monthly reporting (standard-library XLSX writer)
# ---------------------------------------------------------------------------
# Each figure is read from the UPDATED property's Summary sheet (not
# calculated again from Airbnb or Booking transaction rules). This preserves
# existing manually verified TMT, VAT and commission amounts, including for
# properties with no TMT. The report is a dated snapshot of this bulk run.

REPORT_MONTHS = ('January', 'February', 'March', 'April', 'May', 'June',
                 'July', 'August', 'September', 'October', 'November', 'December')
REPORT_FIELDS = ('Client', 'Property / Listing', 'Reservations', 'Invoiced',
                 'Not invoiced', 'Guest invoices', 'Net bank', 'VAT',
                 'Excl. VAT', 'TMT', 'Commission', 'To review')
REPORT_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'


def _as_decimal(value, context):
    from decimal import Decimal, InvalidOperation
    if value in (None, ''):
        raise ValueError(f'{context}: missing financial figure in Summary.')
    try:
        number = Decimal(str(value))
        if not number.is_finite():
            raise ValueError('non-finite figure')
        return number
    except (InvalidOperation, ValueError) as exc:
        raise ValueError(f'{context}: invalid amount {value!r} in Summary.') from exc


def _read_report_source(client, workbook_path, report_year):
    """Read Summary values and period/status counts from the staged workbook."""
    from decimal import Decimal
    book = core.excel_rows(workbook_path)
    if not {'Inputs', 'Airbnb Data', 'Summary'} <= book.keys():
        raise ValueError(f'{client}: workbook is missing a reporting sheet.')
    meta = core.metadata(book)
    summary = {n: cells for n, cells in book['Summary']}
    source_year = summary.get(5, {}).get('D')
    if source_year is None or int(float(source_year)) != report_year:
        raise ValueError(f'{client}: Summary reporting year {source_year!r} does not '
                         f'match the selected report year {report_year}. '
                         'Correct Inputs!B8 / Summary and rerun.')
    headers = summary.get(6, {})
    required = {'E': 'Guest Invoices', 'F': 'Net Bank', 'G': 'VAT',
                'H': 'Amount Excluding VAT', 'I': 'Tourist Tax (TMT)',
                'J': 'Example Management Commission'}
    for col, expected in required.items():
        if core.key(headers.get(col)) != core.key(expected):
            raise ValueError(f'{client}: Summary!{col}6 is not {expected!r}; '
                             'the source financial column order has changed.')
    records = core.table(book['Airbnb Data'])
    monthly = []
    for month in range(1, 13):
        source_row = summary.get(month + 6, {})
        if source_row.get('D') is None or int(float(source_row.get('D'))) != month:
            raise ValueError(f'{client}: Summary row {month + 6} is not month {month}.')
        amounts = [_as_decimal(source_row.get(col),
                               f'{client}, month {month}, cell {col}{month + 6}')
                   for col in required]
        relevant = []
        for rec in records:
            try:
                if int(float(rec.get('year') or 0)) == report_year and int(float(rec.get('month') or 0)) == month:
                    relevant.append(rec)
            except (ValueError, TypeError):
                raise ValueError(f'{client}: reservation {rec.get("code")} has invalid reporting month/year.')
        yes = sum(core.key(r.get('billed')) == 'yes' for r in relevant)
        no = sum(core.key(r.get('billed')) == 'no' for r in relevant)
        review = sum(core.key(r.get('qa')) == 'to review' for r in relevant)
        monthly.append([client, str(meta.get('property') or meta.get('listing') or client),
                        len(relevant), yes, no, *amounts, review])
    annual = summary.get(19, {})
    for field_idx, col in enumerate(required):
        recorded = _as_decimal(annual.get(col), f'{client}, annual {col}19')
        calculated = sum((row[5 + field_idx] for row in monthly), Decimal('0'))
        if abs(recorded - calculated) > Decimal('0.02'):
            raise ValueError(f'{client}: Summary!{col}19 differs from the twelve '
                             f'monthly Summary figures by {recorded-calculated:+.2f} €. '
                             'Please correct the source Summary before making the report.')
    return monthly


def _xml_escape(value):
    from xml.sax.saxutils import escape
    return escape(str(value), {'"': '&quot;', "'": '&apos;'})


def _create_consolidated_xlsx(sheets, report_year, filepath):
    """Create a styled, valid .xlsx with OOXML and no third-party dependency.

    The monthly inputs are snapshots of the updated client Summary sheets.
    Totals and annual overview have Excel formulas with precalculated caches.
    The OOXML structure is validated for Excel-compatible element order.
    """
    from decimal import Decimal
    from xml.sax.saxutils import quoteattr

    def cell(address, value=None, style=0, formula=None, cached=None):
        attrs=f' r="{address}" s="{style}"'
        if formula is not None:
            cv = cached if cached is not None else value
            return (f'<c{attrs}><f>{_xml_escape(formula.lstrip("="))}</f>'
                    f'<v>{cv}</v></c>')
        if value is None:
            return f'<c{attrs}/>'
        if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
            return f'<c{attrs}><v>{value}</v></c>'
        return f'<c{attrs} t="inlineStr"><is><t>{_xml_escape(value)}</t></is></c>'

    def create_sheet(sheet_name, rows, annual=False):
        n=len(rows);first=10;last=first+n-1;total=last+1
        sums={idx:sum((Decimal(str(r[idx])) for r in rows),Decimal('0'))
              for idx in range(2,12)}
        result=[f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<worksheet xmlns="{REPORT_NS}">',
                '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>',
                '<dimension ref="A1:L'+str(total+4)+'"/>',
                '<sheetViews><sheetView workbookViewId="0" showGridLines="0">'
                '<pane xSplit="2" ySplit="9" topLeftCell="C10" activePane="bottomRight" state="frozen"/>'
                '<selection pane="bottomRight" activeCell="C10" sqref="C10"/>'
                '</sheetView></sheetViews>',
                '<sheetFormatPr defaultRowHeight="18"/>',
                '<cols><col min="1" max="1" width="19" customWidth="1"/>'
                '<col min="2" max="2" width="43" customWidth="1"/>'
                '<col min="3" max="5" width="15" customWidth="1"/>'
                '<col min="6" max="9" width="19" customWidth="1"/>'
                '<col min="10" max="11" width="20" customWidth="1"/>'
                '<col min="12" max="12" width="16" customWidth="1"/></cols>',
                '<sheetData>']
        title = f'ANNUAL CLIENT SUMMARY  |  {report_year}' if annual else f'{sheet_name.upper()}  |  {report_year}'
        result.append('<row r="1" ht="35" customHeight="1">')
        for j in range(12):result.append(cell(f'{core.colname(j)}1',title if j==0 else None,1))
        result.append('</row><row r="2" ht="24" customHeight="1">')
        subtitle=('Consolidated from the updated client Summary sheets · '
                  'TMT and commission are recorded values, not new calculations')
        for j in range(12):result.append(cell(f'{core.colname(j)}2',subtitle if j==0 else None,2))
        result.append('</row><row r="4" ht="24" customHeight="1">')
        blocks=[('TOTAL TMT',9),('TOTAL COMMISSION',10),('GUEST INVOICES',5),('PROPERTIES',None)]
        block_starts=(0,3,6,9)
        for b,(label,field) in enumerate(blocks):
            for j in range(block_starts[b],block_starts[b]+3):
                result.append(cell(f'{core.colname(j)}4',label if j==block_starts[b] else None,7 if b<2 else 8))
        result.append('</row><row r="5" ht="37" customHeight="1">')
        for b,(label,field) in enumerate(blocks):
            for j in range(block_starts[b],block_starts[b]+3):
                if j!=block_starts[b]:result.append(cell(f'{core.colname(j)}5',None,9 if b<2 else 21 if b==3 else 10));continue
                if field is None:
                    result.append(cell(f'{core.colname(j)}5',n,21));continue
                fcol=core.colname(field)
                result.append(cell(f'{core.colname(j)}5',style=9 if b<2 else 10,
                                   formula=f'{fcol}{total}',cached=sums[field]))
        result.append('</row><row r="7" ht="23" customHeight="1">')
        explanatory=('All selected properties. Amounts follow each source Summary; '
                     'only Yes/No invoicing statuses contribute to its financial totals.')
        for j in range(12):result.append(cell(f'{core.colname(j)}7',explanatory if j==0 else None,3))
        result.append('</row><row r="9" ht="28" customHeight="1">')
        for j,name in enumerate(REPORT_FIELDS):
            result.append(cell(f'{core.colname(j)}9',name,4 if j not in (9,10) else 5))
        result.append('</row>')
        for i,row in enumerate(rows):
            rn=first+i;result.append(f'<row r="{rn}" ht="23" customHeight="1">')
            for j,value in enumerate(row):
                style= (14 if i%2==0 else 15) if j in (9,10) else (
                       (11 if i%2==0 else 12) if 5<=j<=8 else
                       (16 if i%2==0 else 17) if j in (2,3,4,11) else
                       (0 if i%2==0 else 6))
                if annual and j>=2:
                    col=core.colname(j)
                    src=first+i
                    formula='SUM('+','.join(f"'{month}'!{col}{src}" for month in REPORT_MONTHS)+')'
                    result.append(cell(f'{col}{rn}',style=style,formula=formula,cached=value))
                else:result.append(cell(f'{core.colname(j)}{rn}',value,style))
            result.append('</row>')
        result.append(f'<row r="{total}" ht="31" customHeight="1">')
        for j in range(12):
            addr=f'{core.colname(j)}{total}'
            if j==0:result.append(cell(addr,'TOTAL · '+str(n)+' PROPERTIES',18))
            elif j==1:result.append(cell(addr,None,18))
            else:
                result.append(cell(addr,style=20 if j in (9,10) else 19 if j>=5 else 18,
                                   formula=f'SUM({core.colname(j)}{first}:{core.colname(j)}{last})',
                                   cached=sums[j]))
        result.append('</row>')
        result.append(f'<row r="{total+2}" ht="22" customHeight="1">')
        note=('Source: each updated property workbook · Summary E:J, monthly rows 7–18. '
              'Reservation counts come from Airbnb Data; blank Invoiced? entries are omitted from monetary totals.')
        for j in range(12):result.append(cell(f'{core.colname(j)}{total+2}',note if j==0 else None,3))
        result.append('</row></sheetData>')
        merges=['A1:L1','A2:L2','A7:L7',f'A{total+2}:L{total+2}',
                'A4:C4','D4:F4','G4:I4','J4:L4','A5:C5','D5:F5','G5:I5','J5:L5']
        # OOXML requires autoFilter BEFORE mergeCells. Excel rejects/repairs
        # worksheets if these two XML elements are written in reverse order.
        result.append(f'<autoFilter ref="A9:L{last}"/>')
        result.append('<mergeCells count="'+str(len(merges))+'">'+
                      ''.join(f'<mergeCell ref="{x}"/>' for x in merges)+'</mergeCells>')
        result.append('<printOptions horizontalCentered="1"/>'
                      '<pageMargins left="0.25" right="0.25" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>'
                      '<pageSetup orientation="landscape" paperSize="9" fitToWidth="1" fitToHeight="1"/>')
        result.append('</worksheet>')
        return ''.join(result).encode('utf-8')

    # Built-in numFmt 1 = integer; custom 164 = euro with two decimal places.
    euro='#,##0.00 "€";[Red](#,##0.00 "€")'
    def xf(font=0, fill=0, align='left', num=0, border=0):
        return (f'<xf numFmtId="{num}" fontId="{font}" fillId="{fill}" borderId="{border}" xfId="0" '
                f'applyAlignment="1" applyNumberFormat="1">'
                f'<alignment horizontal="{align}" vertical="center"/></xf>')
    styles=(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<styleSheet xmlns="{REPORT_NS}">'
        f'<numFmts count="1"><numFmt numFmtId="164" formatCode={quoteattr(euro)}/></numFmts>'
        '<fonts count="6">'
        '<font><sz val="10"/><color rgb="FF26354A"/><name val="Aptos"/></font>'
        '<font><b/><sz val="20"/><color rgb="FFFFFFFF"/><name val="Aptos Display"/></font>'
        '<font><sz val="10"/><color rgb="FFACBDD1"/><name val="Aptos"/></font>'
        '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Aptos"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF0B6571"/><name val="Aptos"/></font>'
        '<font><b/><sz val="16"/><color rgb="FF11445A"/><name val="Aptos Display"/></font>'
        '</fonts><fills count="8">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF192E49"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF0F5FA"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1B4567"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFD9EEE5"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF7F9FC"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFEAF3F1"/><bgColor indexed="64"/></patternFill></fill>'
        '</fills><borders count="2">'
        '<border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border><left/><right/><top/><bottom style="hair"><color rgb="FFDDE5ED"/></bottom><diagonal/></border>'
        '</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="22">'+''.join([
          xf(0,0),        # 0 plain text
          xf(1,2),        # 1 title
          xf(2,2),        # 2 subtitle
          xf(0,0),        # 3 explanatory note
          xf(3,4),        # 4 column header
          xf(3,4),        # 5 TMT/commission header
          xf(0,6),        # 6 alternating text
          xf(4,5),        # 7 KPI label mint
          xf(3,4),        # 8 KPI label blue
          xf(5,5,'center',164), # 9 KPI TMT/commission
          xf(5,3,'center',164), # 10 KPI invoices/counts (count also formatted euro? fix below)
          xf(0,0,'right',164,1), # 11 money
          xf(0,6,'right',164,1), # 12 money alternate
          xf(0,0),              # 13 reserved
          xf(4,5,'right',164,1), # 14 TMT/commission
          xf(4,7,'right',164,1), # 15 TMT/commission alternate
          xf(0,0,'center',1,1), # 16 counts
          xf(0,6,'center',1,1), # 17 counts alternate
          xf(3,2),             # 18 grand total text/count
          xf(3,2,'right',164), # 19 grand total money
          xf(3,4,'right',164), # 20 grand total key metric
          xf(5,3,'center',1),   # 21 KPI property count
        ])+'</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '</styleSheet>')
    # The one-month property rows determine the annual list order.
    month_rows={m:sheets[m] for m in REPORT_MONTHS}
    annual=[]
    for idx in range(len(month_rows[REPORT_MONTHS[0]])):
        entries=[month_rows[m][idx] for m in REPORT_MONTHS]
        annual.append([entries[0][0], entries[0][1]]+
                      [sum((Decimal(str(r[c])) for r in entries),Decimal('0'))
                       for c in range(2,12)])
    names=['Annual Overview',*REPORT_MONTHS]
    data={'Annual Overview':annual,**month_rows}
    with zipfile.ZipFile(filepath,'w',compression=zipfile.ZIP_DEFLATED,compresslevel=6) as z:
        z.writestr('[Content_Types].xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'+
          ''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1,14))+
          '</Types>')
        z.writestr('_rels/.rels',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
          '</Relationships>')
        z.writestr('xl/workbook.xml',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
          '<bookViews><workbookView activeTab="0"/></bookViews><sheets>'+
          ''.join(f'<sheet name={quoteattr(name)} sheetId="{i}" r:id="rId{i}"/>' for i,name in enumerate(names,1))+
          '</sheets><calcPr calcMode="auto"/></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels',
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+
          ''.join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1,14))+
          '<Relationship Id="rId14" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
          '</Relationships>')
        z.writestr('xl/styles.xml',styles)
        for i,name in enumerate(names,1):
            z.writestr(f'xl/worksheets/sheet{i}.xml',create_sheet(name,data[name],i==1))
    _verify_report_ooxml(filepath, len(annual))


def _verify_report_ooxml(filepath, expected_clients):
    """Verify ZIP, XML and worksheet schema order before publishing to Excel.

    Basic XML parsing alone misses a defect in earlier reports: the autoFilter
    element was AFTER mergeCells, contrary to Excel's OOXML element sequence.
    """
    from xml.etree import ElementTree as ET
    with zipfile.ZipFile(filepath) as z:
        failed = z.testzip()
        if failed:
            raise ValueError(f'Consolidated workbook contains a damaged member: {failed}')
        for required in ('[Content_Types].xml', '_rels/.rels',
                         'xl/workbook.xml', 'xl/_rels/workbook.xml.rels',
                         'xl/styles.xml'):
            ET.fromstring(z.read(required))
        for number in range(1, 14):
            root = ET.fromstring(z.read(f'xl/worksheets/sheet{number}.xml'))
            children = [element.tag.rsplit('}', 1)[-1] for element in root]
            order = ('sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr',
                     'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection',
                     'protectedRanges', 'scenarios', 'autoFilter', 'sortState',
                     'dataConsolidate', 'customSheetViews', 'mergeCells',
                     'phoneticPr', 'conditionalFormatting', 'dataValidations',
                     'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup')
            positions = [order.index(child) for child in children if child in order]
            if positions != sorted(positions):
                raise ValueError(f'Sheet {number} has elements in an invalid Excel XML order: {children}')
            ns = '{' + REPORT_NS + '}'
            data = root.find(ns + 'sheetData')
            client_rows = [r for r in data.findall(ns + 'row')
                           if 10 <= int(r.get('r', 0)) < 10 + expected_clients]
            if len(client_rows) != expected_clients:
                raise ValueError(f'Sheet {number} contains {len(client_rows)} property rows, expected {expected_clients}.')


def make_consolidated_report(staged, report_year, filepath):
    """Build a report from every verified staged workbook, one row per client."""
    sheets={m:[] for m in REPORT_MONTHS}
    seen=set()
    for client,path in staged:
        if client.casefold() in seen:raise ValueError(f'Repeated report client: {client}')
        seen.add(client.casefold())
        try:
            monthly=_read_report_source(client,path,report_year)
        except ValueError as exc:
            raise ValidationError(
                f'Consolidated report cannot use {client}: {exc}',
                files=[('Affected client workbook',path)]) from exc
        for m,row in zip(REPORT_MONTHS,monthly):sheets[m].append(row)
    for m in REPORT_MONTHS:sheets[m].sort(key=lambda r:(r[0].casefold(),r[1].casefold()))
    _create_consolidated_xlsx(sheets,report_year,filepath)
    return filepath


def run_bulk(clients_root, selection_csv, export, month, year, dry_run=False, run_date=None):
    """Validate every selected client, update only changed workbooks, report all.

    A run with no new reservations or other workbook changes writes zero client
    workbooks but still publishes the consolidated 12-month / annual Summary.
    All changed workbooks are staged and verified before any are published.
    """
    clients_root=Path(clients_root).expanduser().resolve()
    selection_csv=Path(selection_csv).expanduser().resolve()
    export=Path(export).expanduser().resolve()
    today=run_date or date.today()
    if not clients_root.is_dir():
        issue(f'Client workbook folder does not exist: {clients_root}',('Client workbook folder',clients_root))
    if not export.is_file():
        issue(f'Airbnb export not found: {export}',('Airbnb reservations export',export))
    core.month_cutoff(month,year)
    try:
        entries,total=preflight(clients_root,selection_csv,export,month,year)
    except ValidationError:raise
    except Exception as e:
        raise ValidationError(f'Preflight validation failed: {e}',files=[('Airbnb export',export),('Client list',selection_csv)]) from e

    targets={}
    for item,listing,method,n_listings,n_overlap,model in entries:
        if model.get('unchanged'):
            continue
        dest=destination_for(item['anchor'],today)
        if dest.exists():issue(f'Output already exists: {dest}',('Client folder',dest.parent))
        if item['file']==dest:issue('Cannot overwrite input workbook.',('Client workbook',item['file']))
        targets[item['client']]=dest
    if len(set(targets.values()))!=len(targets):
        issue('Two clients are trying to write to the same destination.',('Client list',selection_csv))
    print(f'PREFLIGHT PASSED: {len(entries)} selected workbooks, {total} unique Airbnb reservations, '
          f'{len(targets)} client workbook(s) requiring an update.')
    for item,listing,method,n_listings,n_overlap,model in entries:
        dest=targets.get(item['client'])
        output=dest.name if dest else '(unchanged: no new file)'
        print(f'{item["client"]:<20} | latest={item["file"].name} | new={len(model["added"]):3} | output={output}')
    if dry_run:
        print('PREFLIGHT ONLY. No workbooks or report created.')
        return entries
    with tempfile.TemporaryDirectory(prefix='.bulk_stage_',dir=clients_root) as stage_path:
        stage=Path(stage_path)
        staged=[];report_inputs=[]
        for i,(item,listing,method,n_listings,n_overlap,model) in enumerate(entries):
            inp=item['file']
            changed=not model.get('unchanged')
            dest=targets.get(item['client'])
            if changed:
                draft=stage/f'{i:03d}.xlsx'
                try:
                    core.write_xlsx(model,inp,draft)
                    original=core.table(core.excel_rows(inp)['Airbnb Data'])
                    updated=core.table(core.excel_rows(draft)['Airbnb Data'])
                    old={r['code']:r for r in original};new={r['code']:r for r in updated}
                    if not set(old).issubset(new) or len(new)!=len(old)+len(model['added']):
                        raise ValueError('Reservation count mismatch or historical code missing.')
                    preserved=('earnings','stay','cleaning','host_fee','property_taxes',
                               'vat','tax_expected','invoice_expected','commissionable','commission','qa','billed')
                    for code,before in old.items():
                        after=new[code]
                        for field in preserved:
                            if before.get(field) not in (None,'') and before.get(field)!=after.get(field):
                                raise ValueError(f'Existing reservation {code}: {field} changed unexpectedly.')
                    with zipfile.ZipFile(draft) as z:
                        if z.testzip() is not None:raise ValueError('Invalid Excel file ZIP data.')
                except Exception as e:
                    raise ValidationError(f'{item["client"]}: file generation failed: {e}. Save corrections and retry. No client outputs were published.',
                                files=[('Client workbook',inp),('Airbnb reservations export',export)]) from e
                staged.append((draft,dest))
                report_input=draft
            else:
                # Read the current authoritative file directly for reporting.
                # No duplicate is staged or saved beside the client's workbook.
                report_input=inp
            report_inputs.append((item['client'],report_input))
        report_stage=stage/'Consolidated_Client_Summary.xlsx'
        try:
            make_consolidated_report(report_inputs,year,report_stage)
            report_book=core.excel_rows(report_stage)
            if set(report_book)!={'Annual Overview',*REPORT_MONTHS}:
                raise ValueError('Consolidated report is missing monthly tabs.')
            expected_count=len(entries)
            for tab in report_book:
                detail=[rn for rn,values in report_book[tab]
                        if 10<=rn<10+expected_count and values.get('A')]
                if len(detail)!=expected_count:
                    raise ValueError(f'Consolidated report {tab}: expected {expected_count} clients; found {len(detail)}.')
        except ValidationError:raise
        except Exception as exc:
            raise ValidationError(f'Could not build/verify consolidated Summary report: {exc}. '
                                  'Nothing has been published. Correct the workbook data and retry.',
                                  files=[('Client workbook folder',clients_root)]) from exc
        # Exactly one report per SELECTED reporting month. Repeated runs update
        # that file atomically rather than accumulating timestamped copies.
        report_folder=HOME/'Consolidated Reports'
        report_dest=report_folder/f'Consolidated_Client_Summary_{year}-{month:02d}.xlsx'
        published=[]
        report_temp=None
        try:
            report_folder.mkdir(parents=True,exist_ok=True)
            for _,dest in staged:
                if dest.exists():
                    issue(f'Another file appeared during processing: {dest}. Nothing will be overwritten.',
                          ('Client folder',dest.parent))
            for draft,dest in staged:
                with draft.open('rb') as src, dest.open('xb') as target:
                    shutil.copyfileobj(src,target)
                published.append(dest)
            # Stage the replacement beside the destination for a same-volume,
            # atomic os.replace(). If Excel has it open, the previous monthly
            # report stays unchanged and newly-created client files roll back.
            with tempfile.NamedTemporaryFile(mode='wb',prefix='.consolidated_',
                     suffix='.tmp',dir=report_folder,delete=False) as target:
                report_temp=Path(target.name)
                with report_stage.open('rb') as src:
                    shutil.copyfileobj(src,target)
                target.flush()
                os.fsync(target.fileno())
            os.replace(report_temp,report_dest)
            report_temp=None
        except Exception as e:
            if report_temp is not None:
                try:report_temp.unlink(missing_ok=True)
                except OSError:pass
            for dest in reversed(published):
                try:dest.unlink(missing_ok=True)
                except OSError:pass
            if isinstance(e,ValidationError):raise
            raise ValidationError(f'Could not publish all files: {e}. Newly created client outputs were rolled back '
                                  'and any existing monthly report was preserved. Close the report in Excel and retry.',
                                  files=[('Consolidated reports folder',report_folder),
                                         ('Client workbook folder',clients_root)]) from e
    print(f'COMPLETE: {len(staged)} dated client workbook(s) saved; '
          f'{len(entries)-len(staged)} existing workbook(s) reused unchanged.\n'
          f'Consolidated monthly report (replaced if previously present): {report_dest}')
    return entries


def choose_gui(defaults):
    import tkinter as tk
    from tkinter import ttk,filedialog,messagebox
    root=tk.Tk();root.title('Bulk reservations updater · v9.3');root.geometry('925x460');root.minsize(720,420)
    main=ttk.Frame(root,padding=23);main.pack(fill='both',expand=True);main.columnconfigure(0,weight=1)
    fields=[tk.StringVar(value=str(x)) for x in (defaults.clients_root,defaults.selection_csv,defaults.export)]
    mo=tk.StringVar(value=str(defaults.month));year=tk.StringVar(value=str(defaults.year))
    dry=tk.BooleanVar(value=defaults.dry_run);result={'data':None}
    ttk.Label(main,text='Bulk reservations · v9.3',font=('Segoe UI',16,'bold')).grid(row=0,column=0,columnspan=3,sticky='w',pady=(0,8))
    ttk.Label(main,text='Automatically uses the newest date in each workbook filename (not the file modification time). Dated copies are saved in the same client folder.',wraplength=855).grid(row=1,column=0,columnspan=3,sticky='w',pady=(0,13))
    labels=['Client workbooks folder','Clients_To_Run.csv','Global reservations spreadsheet']
    for i,label in enumerate(labels):
        row=2+i*2
        ttk.Label(main,text=f'{i+1}. {label}').grid(row=row,column=0,columnspan=3,sticky='w')
        ttk.Entry(main,textvariable=fields[i]).grid(row=row+1,column=0,columnspan=2,sticky='ew',padx=(0,10),pady=(0,8))
        def browse(n=i):
            path=(filedialog.askdirectory(parent=root) if n==0 else
                  filedialog.askopenfilename(parent=root,filetypes=[('CSV','*.csv')] if n==1 else [('Excel','*.xlsx')]))
            if path:fields[n].set(path)
        ttk.Button(main,text='Browse',command=browse).grid(row=row+1,column=2,pady=(0,8))
    controls=ttk.Frame(main);controls.grid(row=8,column=0,columnspan=3,sticky='w',pady=(6,5))
    ttk.Label(controls,text='Month').pack(side='left',padx=(0,7))
    ttk.Combobox(controls,textvariable=mo,values=[str(x) for x in range(1,13)],width=6,state='readonly').pack(side='left',padx=(0,16))
    ttk.Label(controls,text='Year').pack(side='left',padx=(0,7))
    ttk.Entry(controls,textvariable=year,width=9).pack(side='left')
    ttk.Checkbutton(main,text='Preflight only — validate without generating files',variable=dry).grid(row=9,column=0,columnspan=3,sticky='w',pady=6)
    def submit():
        try:
            month=int(mo.get());y=int(year.get());core.month_cutoff(month,y)
            if not all(f.get().strip() for f in fields):raise ValueError('Please complete all three file/folder fields.')
            result['data']=([x.get().strip() for x in fields],month,y,dry.get());root.destroy()
        except Exception as e:messagebox.showerror('Invalid inputs',str(e),parent=root)
    buttons=ttk.Frame(main);buttons.grid(row=10,column=0,columnspan=3,sticky='e',pady=(9,0))
    ttk.Button(buttons,text='Cancel',command=root.destroy).pack(side='left',padx=10)
    ttk.Button(buttons,text='Run',command=submit).pack(side='left')
    root.mainloop();return result['data']


def open_in_editor(path):
    path=Path(path)
    if not path.exists():raise FileNotFoundError(path)
    if sys.platform=='win32':os.startfile(str(path))
    elif sys.platform=='darwin':subprocess.Popen(['open',str(path)])
    else:subprocess.Popen(['xdg-open',str(path)])


def correction_dialog(error):
    """User edits the affected reservation in Excel; Retry reruns all checks."""
    import tkinter as tk
    from tkinter import ttk,messagebox
    app=tk.Tk();app.title('Please correct the reservation');app.geometry('820x410')
    outer=ttk.Frame(app,padding=20);outer.pack(fill='both',expand=True)
    ttk.Label(outer,text='Data correction required',font=('Segoe UI',14,'bold')).pack(anchor='w',pady=(0,8))
    box=tk.Text(outer,height=9,wrap='word',background='#F4F5F7',font=('Segoe UI',10),padx=10,pady=9)
    box.insert('1.0',str(error)+'\n\nOpen the indicated spreadsheet, correct the affected reservation, SAVE and CLOSE the file, then choose Retry. The full batch will be rechecked before any files are published.')
    box.configure(state='disabled');box.pack(fill='both',expand=True)
    actions=ttk.Frame(outer);actions.pack(fill='x',pady=12)
    seen=set()
    for label,path in error.files:
        if path in seen or not path.exists():continue
        seen.add(path)
        def open_path(p=path):
            try:open_in_editor(p)
            except Exception as exc:messagebox.showerror('Cannot open file',str(exc),parent=app)
        ttk.Button(actions,text=f'Open {label}',command=open_path).pack(side='left',padx=(0,10))
    result={'retry':False}
    buttons=ttk.Frame(outer);buttons.pack(anchor='e')
    ttk.Button(buttons,text='Cancel entire run',command=app.destroy).pack(side='left',padx=10)
    def retry():result['retry']=True;app.destroy()
    ttk.Button(buttons,text='Retry after saving',command=retry).pack(side='left')
    app.mainloop();return result['retry']


def main(argv=None):
    now=datetime.now()
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--clients-root',default=str(HOME/'Client workbooks'))
    parser.add_argument('--selection-csv',default=str(HOME/'Clients_To_Run.csv'))
    parser.add_argument('--export',default=str(HOME/'Exports'/'reservations_Example Client.xlsx'))
    parser.add_argument('--month',type=int,default=now.month)
    parser.add_argument('--year',type=int,default=now.year)
    parser.add_argument('--dry-run',action='store_true')
    parser.add_argument('--no-gui',action='store_true')
    args=parser.parse_args(argv)
    # Show precisely which copies are being executed, avoiding confusion when
    # Windows has saved downloaded updates as bulk_update (2).py, etc.
    print(f'UPDATER v9.3 | Script: {Path(__file__).resolve()} | Core: {Path(core.__file__).resolve()}', flush=True)
    if not args.no_gui:
        selection=choose_gui(args)
        if selection is None:return 0
        paths,args.month,args.year,args.dry_run=selection
        args.clients_root,args.selection_csv,args.export=paths
    while True:
        try:
            entries=run_bulk(args.clients_root,args.selection_csv,args.export,args.month,args.year,args.dry_run)
            break
        except ValidationError as exc:
            print('CORRECTION REQUIRED:',exc,file=sys.stderr)
            if args.no_gui:return 1
            if not correction_dialog(exc):return 1
            # All source files are reloaded here on each retry.
        except Exception as exc:
            print('UNEXPECTED ERROR:',exc,file=sys.stderr)
            if not args.no_gui:
                from tkinter import messagebox
                messagebox.showerror('Unexpected error',str(exc))
            return 1
    if not args.no_gui:
        from tkinter import messagebox
        messagebox.showinfo('Preflight passed' if args.dry_run else 'Bulk update complete',
                            f'{len(entries)} client workbooks checked.\n'+
                            ('No files were created.' if args.dry_run else 'Updated client workbooks are in their folders.\nConsolidated Summary is in Consolidated Reports (one file per reporting month).'))
    return 0


if __name__=='__main__':sys.exit(main())
