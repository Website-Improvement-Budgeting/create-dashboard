"""SILOG Budget Position Manager V1. Additive only; caller owns transaction.
Standalone preview CLI; no production apply CLI. Requires locked daily module.
"""
import argparse
import hashlib
import json
import os
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from datetime import datetime
from collections import Counter
import refresh_budget_harian as r

VERSION = 'BUDGET_POSITION_V1_ADDITIVE'
MASTER_SHEETS = {'MASTER CI', 'MASTER FC', 'MASTER FUND'}


def budget_blob(blob):
    """Hide master sheets from locked parser without rewriting any cell/cache."""
    if not blob or len(blob) > r.MAX_UPLOAD:
        raise r.RefreshError('File kosong atau melebihi batas 20 MB.')
    with ZipFile(BytesIO(blob)) as src:
        if sum(i.file_size for i in src.infolist()) > 150*1024*1024 or len(src.infolist()) > 2000:
            raise r.RefreshError('Struktur Excel terlalu besar.')
        if 'xl/vbaProject.bin' in src.namelist():
            raise r.RefreshError('File bermakro tidak didukung.')
        root = ET.fromstring(src.read('xl/workbook.xml'))
        ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        sheets = root.find(ns+'sheets')
        if sheets is None:
            raise r.RefreshError('Workbook tidak memiliki sheet.')
        names = [r.text(x.attrib['name']) for x in sheets]
        if len(names) != len(set(names)):
            raise r.RefreshError('Nama sheet duplikat.')
        if set(names)-set(r.ENTITIES)-MASTER_SHEETS:
            raise r.RefreshError('Sheet tidak dikenal.')
        if not set(names).intersection(r.ACTIVE_ENTITIES):
            raise r.RefreshError('Tidak ada sheet budget Entity aktif.')
        if not set(names).intersection(MASTER_SHEETS):
            return blob
        for sheet in list(sheets):
            if r.text(sheet.attrib['name']) in MASTER_SHEETS:
                sheets.remove(sheet)
        # Defined names are not used by the value-only NRM parser.
        # Remove them from the temporary view to avoid stale sheet indexes.
        defined = root.find(ns+'definedNames')
        if defined is not None:
            root.remove(defined)
        out = BytesIO()
        with ZipFile(out, 'w') as dst:
            for item in src.infolist():
                dst.writestr(item, ET.tostring(root, encoding='utf-8', xml_declaration=True) if item.filename=='xl/workbook.xml' else src.read(item))
        return out.getvalue()


def plan(rows, issues, notes, counts, master, year):
    ents, biros, fcs, cis, _, old = master
    if set(ents) != set(r.ACTIVE_ENTITIES) or any(x['entity_id'] not in ents.values() for x in old):
        raise r.RefreshError('Target harus memiliki enam Entity aktif SILOG-CLEAN.')
    result = r.compare(rows, issues, notes, counts, master, year)
    new_rows = {(x['entity'], x['line']) for x in result['findings'] if x['kind']=='new'}
    inserts = []
    emitted = set()
    for row in rows:
        identity = (row['entity'], row['line'])
        if identity not in new_rows or identity in emitted:
            continue
        emitted.add(identity)
        e = ents[row['entity']]
        key = (year,e,biros[e,row['biro']],fcs[row['fc']] if row['fc'] else None,cis[row['ci']], 'FC_CI' if row['fc'] else 'CI_ONLY')
        inserts.append(dict(key=key, amounts={k:row[k] for k in r.AMOUNTS}, entity=row['entity'], biro=row['biro'], fc=row['fc'], ci=row['ci'], line=row['line']))
    if len(inserts)!=result['counts']['new'] or len({x['key'] for x in inserts})!=len(inserts):
        raise r.RefreshError('Rekonsiliasi posisi baru gagal.')
    findings = [x for x in result['findings'] if not (x['kind']=='empty' and x['message'].startswith('Tidak ada posisi existing yang valid dan cocok.') and inserts)]
    errors = [x for x in findings if r.FINDING_TYPES[x['kind']][1]=='block']
    # Existing matched rows are deliberately not updated by this module.
    return dict(version=VERSION, year=year, counts=result['counts'], inserts=inserts, findings=findings, notes=notes, errors=errors, blocking_count=len(errors), ready=bool(inserts) and not errors, before=result['before'], after={k:result['before'][k]+sum((x['amounts'][k] for x in inserts),r.ZERO) for k in r.AMOUNTS})


def prepare(conn, blob, year, cutoff, lock=False):
    if not isinstance(year,int) or isinstance(year,bool) or not 2000<=year<=2100:
        raise r.RefreshError('Tahun anggaran tidak valid.')
    if isinstance(cutoff,str):
        cutoff=r.parse_cutoff(cutoff,year)
    if not isinstance(cutoff,datetime) or cutoff.tzinfo is None or cutoff.astimezone(r.JAKARTA).year!=year or cutoff>datetime.now(r.JAKARTA):
        raise r.RefreshError('Tanggal posisi data tidak valid.')
    rows,issues,notes,counts=r.read_excel(budget_blob(blob),daily=True)
    with conn.cursor() as cur:
        if lock:
            if conn.autocommit:
                raise r.RefreshError('Transaksi wajib aktif.')
            cur.execute("SET LOCAL lock_timeout = '10s'")
            cur.execute("SET LOCAL statement_timeout = '120s'")
            cur.execute('LOCK TABLE public.budget_master IN EXCLUSIVE MODE')
            cur.execute('LOCK TABLE public.unit_entity,public.biro,public.funds_center,public.commitment_item,public.master_ci IN SHARE MODE')
        master=r.load_master(cur,year)
        report=plan(rows,issues,notes,counts,master,year)
        cur.execute("""SELECT COUNT(*) FROM public.approval_decision ad
            JOIN public.budget_request br ON br.request_id=ad.request_id
            JOIN public.budget_master bm ON bm.budget_id=br.budget_id
            WHERE bm.budget_year=%s AND ad.decision IN ('Approve','Open Budget','Approve with Reallocation')
              AND ad.decision_date >= %s""",(year,cutoff))
        late=cur.fetchone()[0]
        if late:
            error=r.finding('approval',f'{late} keputusan approval pada/setelah batas posisi data.')
            report['findings'].append(error); report['errors'].append(error)
            report['blocking_count']+=1; report['ready']=False
        report['fingerprint']=hashlib.sha256(repr((VERSION,year,cutoff.isoformat(),hashlib.sha256(blob).hexdigest(),tuple(sorted(m.items(),key=str) for m in master[:4]),sorted(master[4]),master[5],report,late)).encode()).hexdigest()
        return report


def apply(conn,blob,year,cutoff,expected):
    """INSERT only after locked revalidation. Never commit or rollback internally."""
    from psycopg2.extras import execute_values
    if conn.autocommit or conn.isolation_level not in (None, 1):
        raise r.RefreshError('Apply memerlukan transaksi READ COMMITTED, tanpa autocommit.')
    report=prepare(conn,blob,year,cutoff,lock=True)
    if not report['ready'] or report['fingerprint']!=expected:
        raise r.RefreshError('Preview berubah, tidak ada posisi baru, atau terdapat blocking error.')
    columns=r.KEYS+r.AMOUNTS
    records=[x['key']+tuple(x['amounts'][k] for k in r.AMOUNTS) for x in report['inserts']]
    with conn.cursor() as cur:
        returned=execute_values(cur,'INSERT INTO public.budget_master ('+','.join(columns)+') VALUES %s RETURNING budget_id,'+','.join(columns),records,page_size=500,fetch=True)
        if Counter(tuple(x[1:]) for x in returned)!=Counter(records) or len({x[0] for x in returned})!=len(records):
            raise r.RefreshError('Rekonsiliasi INSERT gagal; caller wajib rollback.')
    return len(returned)


def main():
    import psycopg2
    from dotenv import load_dotenv
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('mode',choices=['preview']); p.add_argument('excel',type=Path)
    p.add_argument('--year',type=int,required=True); p.add_argument('--cutoff',required=True)
    p.add_argument('--report',type=Path,default=Path('budget_position_preview.json'))
    a=p.parse_args(); load_dotenv('.env',override=True); os.umask(0o077)
    conn=psycopg2.connect(os.environ['DATABASE_URL'],connect_timeout=15)
    try:
        conn.set_session(readonly=True,isolation_level='REPEATABLE READ')
        report=prepare(conn,a.excel.read_bytes(),a.year,a.cutoff)
        a.report.write_text(json.dumps(report,default=str,ensure_ascii=False,indent=2),encoding='utf-8')
        print(json.dumps({k:v for k,v in report.items() if k not in ('findings','notes','inserts','errors')},default=str,indent=2))
        print('Report:',a.report)
    finally:
        conn.rollback(); conn.close()

if __name__=='__main__': main()
