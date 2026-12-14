"""Local invoice planning and journal checks only. No portal or issuance code."""
import argparse, csv, hashlib, json, re
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import airbnb_core_v8_5 as core
import bulk_update as bulk

CENT = Decimal('0.01')
RATES = {Decimal('0.04'): '4% - Taxa Reduzida - RA Madeira',
         Decimal('0.22'): '22% - Taxa Normal - RA Madeira'}
HEADERS = {'A':'code','B':'guest','C':'start','D':'end','I':'stay','J':'cleaning',
           'M':'vat_base','N':'vat','O':'tax_expected','P':'invoice_expected',
           'T':'description','U':'qa','X':'billed'}

def require(condition, message):
    if not condition: raise ValueError(message)

def dec(value, label):
    try:
        d = Decimal(str(value))
        require(d.is_finite() and d >= 0, f'{label}: must be finite and nonnegative')
        return d
    except Exception as exc:
        raise ValueError(f'{label}: missing or invalid amount/rate') from exc

def cents(value):
    return value.quantize(CENT, rounding=ROUND_HALF_UP)

def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()

def read_selection(path, root):
    with path.open(encoding='utf-8-sig', newline='') as f:
        sample=f.read(4096); f.seek(0)
        reader=csv.DictReader(f, delimiter=';' if sample.splitlines()[0].count(';')>sample.splitlines()[0].count(',') else ',')
        fields={core.key(h):h for h in reader.fieldnames or []}
        require({'run','client','workbook','invoice'} <= fields.keys(), 'CSV must contain Run, Client, Workbook, Invoice.')
        selected=[]; names=set(); paths=set()
        for n,r in enumerate(reader,2):
            flag=core.key(r.get(fields['invoice']))
            require(flag in ('yes','no'), f'CSV row {n}: Invoice must be Yes or No.')
            if flag!='yes': continue
            client=str(r.get(fields['client']) or '').strip()
            relative=Path(str(r.get(fields['workbook']) or '').strip().replace('\\','/'))
            anchor=(root/relative).resolve()
            require(client and not relative.is_absolute() and anchor.is_relative_to(root) and anchor.suffix.lower()=='.xlsx', f'CSV row {n}: invalid client/workbook.')
            require(client.casefold() not in names and anchor not in paths, f'CSV row {n}: duplicate selected client/workbook.')
            names.add(client.casefold()); paths.add(anchor)
            selected.append((client,anchor,bulk.latest_for(anchor)))
        return selected

def workbook_plan(client, anchor, path):
    initial_hash=sha(path)
    book=core.excel_rows(path)
    require(sha(path)==initial_hash, f'{client}: workbook changed while being read.')
    rows=book['Airbnb Data']; ins=book['Inputs']
    header,cols=core.find_header(rows, ('code','qa','billed'))
    require(header==5 and all(cols.get(k)==v for k,v in HEADERS.items()), f'{client}: unexpected Airbnb Data column layout.')
    actual=[]; seen=set()
    for rn,v in rows:
        if rn<=header or not v.get('A'): continue
        code=str(v['A']).strip().upper()
        require(code and code not in seen, f'{client}: duplicate or empty reservation ID at row {rn}.')
        seen.add(code)
        if core.key(v.get('U'))=='validated' and core.key(v.get('X'))=='no': actual.append((rn,v,code))
    plan={'client':client,'anchor':anchor,'path':path,'hash':initial_hash,'items':[]}
    if not actual: return plan
    for n,label in ((5,'rnal'),(6,'nif')):
        require(core.key(core.cell(ins,n,'G'))==label, f'{client}: expected {label} label in Inputs!G{n}.')
    nif_raw=core.cell(ins,6,'H')
    nif=str(nif_raw or '').strip()
    if re.fullmatch(r'\d{9}\.0',nif): nif=nif[:-2]
    require(re.fullmatch(r'\d{9}',nif), f'{client}: Inputs!H6 must contain a nine-digit NIF.')
    rnal=str(core.cell(ins,5,'H') or '').strip()
    require(rnal, f'{client}: missing RNAL in Inputs!H5.')
    rate=dec(core.cell(ins,5,'E'),f'{client}: Inputs!E5')
    require(rate in RATES, f'{client}: unsupported VAT rate in E5. Only Madeira 4% and 22% are configured; no assumed VAT exemption.')
    plan.update(nif=nif,rate=rate)
    for rn,v,code in actual:
        tag=f'{client} row {rn} ({code})'
        guest=str(v.get('B') or '').strip(); desc=str(v.get('T') or '').strip()
        require(guest and desc and code in desc.upper(), f'{tag}: missing guest, description or reservation ID in description.')
        start=core.date(v.get('C')).date(); end=core.date(v.get('D')).date()
        require(start<end<=date.today(), f'{tag}: invalid or future check-out date.')
        vals={k:cents(dec(v.get(k),f'{tag} column {k}')) for k in 'IJMNOP'}
        require(vals['I'] or vals['J'], f'{tag}: no accommodation or cleaning amount.')
        if rnal.casefold() not in desc.casefold(): desc += f' RNAL: {rnal}.'
        plan['items'].append({'code':code,'row':rn,'guest':guest,'end':end,'description':desc,
                              'stay':vals['I'],'cleaning':vals['J'],'vat':vals['N'],
                              'tmt':vals['O'],'total':vals['P']})
    return plan

def print_plan(plans):
    total=Decimal(0); count=0
    for p in plans:
        print(f'\n{p["client"]} | {p["path"].name} | {len(p["items"])} eligible')
        for i in p['items']:
            count+=1; total+=i['total']
            print(f'  {i["code"]} | {i["end"]:%d/%m/%Y} | stay {i["stay"]:.2f} + cleaning {i["cleaning"]:.2f} + VAT {i["vat"]:.2f} + TMT {i["tmt"]:.2f} = EUR {i["total"]:.2f}')
    print(f'\nTOTAL: {count} invoices / EUR {total:.2f}')
    return count

def journal_read(path):
    states={}
    if path.exists():
        with path.open(encoding='utf-8') as f:
            for n,line in enumerate(f,1):
                e=json.loads(line); code=e['code']; state=e['state']
                require(state in ('PENDING','ISSUED','RECORDED'), f'Invalid journal state at line {n}.')
                require({'PENDING':None,'ISSUED':'PENDING','RECORDED':'ISSUED'}[state]==states.get(code),f'Invalid journal transition for {code} at line {n}.')
                states[code]=state
    return states

def check_journal(plans,path):
    states=journal_read(path)
    unresolved=[k for k,v in states.items() if v!='RECORDED']
    require(not unresolved, 'Unresolved portal submissions in journal: '+', '.join(unresolved)+'. Check the portal and workbook manually before any further issuance. Do not delete the journal.')
    codes=set()
    for p in plans:
        for i in p['items']:
            c=i['code']
            require(c not in codes, f'Reservation {c} selected more than once.')
            require(c not in states, f'{c} was already recorded in the journal but is marked No in Excel. Reconcile manually; do not reissue.')
            codes.add(c)

def check_source(p):
    require(bulk.latest_for(p['anchor'])==p['path'], f'{p["client"]}: a newer workbook appeared. Stop and rerun preview.')
    require(sha(p['path'])==p['hash'], f'{p["client"]}: workbook changed since preview. Stop and rerun.')
    require(not p['path'].with_name('~$'+p['path'].name).exists(), f'Close Excel: {p["path"].name}')

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Preview only; never issue invoices")
    parser.add_argument("root", type=Path)
    parser.add_argument("selection", type=Path)
    parser.add_argument("journal", type=Path)
    args = parser.parse_args()
    plans = [workbook_plan(*item) for item in read_selection(args.selection, args.root.resolve())]
    check_journal(plans, args.journal)
    print_plan(plans)
