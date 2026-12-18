"""SILOG integrated refresh V2 (master full sync + CI from budget sheets). Preview-only CLI; apply is for a trusted caller.
Caller commits only on success. On failure apply rolls back the transaction.
No changes to the three locked modules. PostgreSQL READ COMMITTED for apply.
"""
import argparse
import hashlib
import json
import os
from datetime import datetime
from pathlib import Path
from zipfile import ZipFile
from io import BytesIO
from xml.etree import ElementTree as ET
import refresh_master_data as m
import refresh_budget_harian as r
import budget_position_manager as p

VERSION = 'INTEGRATED_REFRESH_V2'


def digest(value):
    return hashlib.sha256(json.dumps(value, sort_keys=True, default=str, ensure_ascii=False).encode()).hexdigest()


def workbook_names(blob):
    if not blob or len(blob)>r.MAX_UPLOAD:
        raise r.RefreshError('Ukuran file tidak valid.')
    with ZipFile(BytesIO(blob)) as z:
        if len(z.infolist())>2000 or sum(i.file_size for i in z.infolist())>150*1024*1024 or 'xl/vbaProject.bin' in z.namelist():
            raise r.RefreshError('Struktur workbook tidak valid.')
        root=ET.fromstring(z.read('xl/workbook.xml'))
    ns='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    names=[r.text(x.attrib['name']) for x in root.findall(ns+'sheets/'+ns+'sheet')]
    if not names or len(names)!=len(set(names)) or set(names)-set(r.ENTITIES)-set(m.SPECS):
        raise r.RefreshError('Nama sheet tidak dikenal atau duplikat.')
    if not set(names)&(set(r.ACTIVE_ENTITIES)|set(m.SPECS)):
        raise r.RefreshError('Tidak ada sheet aktif untuk diproses.')
    return names


def normalize_cutoff(year,cutoff):
    if not isinstance(year,int) or isinstance(year,bool) or not 2000<=year<=2100:
        raise r.RefreshError('Tahun tidak valid.')
    if isinstance(cutoff,str): cutoff=r.parse_cutoff(cutoff,year)
    if not isinstance(cutoff,datetime) or cutoff.tzinfo is None or cutoff.astimezone(r.JAKARTA).year!=year or cutoff>datetime.now(r.JAKARTA):
        raise r.RefreshError('Tanggal posisi data tidak valid.')
    return cutoff.astimezone(r.JAKARTA)


def project(master, master_report):
    """Temporary negative IDs exist only in memory, never in SQL."""
    ents,biros,fcs,cis,ranges,old=master
    fcs,cis=dict(fcs),dict(cis)
    for sheet,dest in (('MASTER CI',cis),('MASTER FC',fcs)):
        for target in master_report.get('new_targets',{}).get(sheet,[]):
            if target not in dest:
                dest[target]=min([0,*dest.values()])-1
    return ents,biros,fcs,cis,ranges,old


def late_count(cur,year,cutoff):
    cur.execute("""SELECT COUNT(*) FROM public.approval_decision ad
      JOIN public.budget_request br ON br.request_id=ad.request_id
      JOIN public.budget_master bm ON bm.budget_id=br.budget_id
      WHERE bm.budget_year=%s AND ad.decision IN ('Approve','Open Budget','Approve with Reallocation')
      AND ad.decision_date >= %s""",(year,cutoff))
    return cur.fetchone()[0]


def budget_plan(rows,issues,notes,counts,master,year,late):
    pos=p.plan(rows,issues,notes,counts,master,year)
    daily=r.compare(rows,issues,notes,counts,master,year)
    findings=list(pos['findings'])
    if late:
        findings.append(r.finding('approval',f'{late} keputusan approval pada/setelah batas posisi data.'))
    errors=[x for x in findings if r.FINDING_TYPES[x['kind']][1]=='block']
    inserts=pos['inserts']; changes=daily['changes']
    after={k:daily['after'][k]+sum((x['amounts'][k] for x in inserts),r.ZERO) for k in r.AMOUNTS}
    return dict(counts=pos['counts'],inserts=inserts,changes=changes,findings=findings,errors=errors,notes=notes,before=daily['before'],after=after)


def prepare(conn,blob,year,cutoff):
    cutoff=normalize_cutoff(year,cutoff)
    names=workbook_names(blob)
    has_budget=bool(set(names)&set(r.ACTIVE_ENTITIES))
    with conn.cursor() as cur:
        state=m.snapshot(cur)
        budget_names=m.budget_ci_names(blob,r.ACTIVE_ENTITIES) if has_budget else None
        master_report=m.plan(blob,state,budget_names)
        master=r.load_master(cur,year)
        if set(master[0])!=set(r.ACTIVE_ENTITIES) or any(x['entity_id'] not in master[0].values() for x in master[5]):
            raise r.RefreshError('Target bukan enam Entity aktif SILOG-CLEAN.')
        late=late_count(cur,year,cutoff) if has_budget else 0
    # Validate DB code length against the actual varchar(50) schema before publish.
    master_errors=list(master_report['errors'])
    for x in master_report['inserts']+master_report['remaps']:
        if any(len(str(x.get(k) or ''))>50 for k in ('source_from','source_to','target','new_target')):
            master_errors.append(m.issue('code_length',x['sheet'],'Kode melebihi varchar(50).',line=x['line']))
    for sheet,codes in master_report['new_targets'].items():
        for c in codes:
            if len(c)>50: master_errors.append(m.issue('code_length',sheet,f'Kode {c} melebihi varchar(50).'))
    projected=project(master,master_report) if not master_errors else master
    budget=None
    if has_budget:
        rows,issues,notes,counts=r.read_excel(p.budget_blob(blob),daily=True)
        budget=budget_plan(rows,issues,notes,counts,projected,year,late)
    errors=master_errors+(budget['errors'] if budget else [])
    summary=dict(master_targets=sum(len(v) for v in master_report['new_targets'].values()),master_mappings=len(master_report['inserts']),master_updates=len(master_report['remaps']),master_deletes=len(master_report['deletes']),master_names=len(master_report['name_fills']),budget_updates=len(budget['changes']) if budget else 0,budget_inserts=len(budget['inserts']) if budget else 0,budget_existing=len(master[5]))
    summary['budget_after']=summary['budget_existing']+summary['budget_inserts']
    report=dict(version=VERSION,year=year,cutoff=cutoff.isoformat(),master=master_report,budget=budget,summary=summary,errors=errors,blocking_count=len(errors),ready=not errors and any(summary[k] for k in ('master_targets','master_mappings','master_updates','master_deletes','master_names','budget_updates','budget_inserts')),ignored_vuds='VUDS' in names)
    report['fingerprint']=digest([hashlib.sha256(blob).hexdigest(),state,[sorted(x.items(),key=str) for x in master[:4]],sorted(master[4]),master[5],late,report])
    return report


def canonical(plan,master):
    """Compare new positions using codes, not provisional or generated IDs."""
    fcs={v:k for k,v in master[2].items()}; cis={v:k for k,v in master[3].items()}
    return [(x['key'][0],x['key'][1],x['key'][2],fcs.get(x['key'][3]),cis[x['key'][4]],x['key'][5],tuple(x['amounts'][k] for k in r.AMOUNTS),x['entity'],x['line']) for x in plan['inserts']]


def apply(conn,blob,year,cutoff,expected):
    """Fresh writable READ COMMITTED transaction required. No internal commit."""
    from psycopg2.extensions import TRANSACTION_STATUS_IDLE
    if conn.autocommit or conn.isolation_level!=1 or conn.get_transaction_status()!=TRANSACTION_STATUS_IDLE:
        raise r.RefreshError('Gunakan transaksi baru READ COMMITTED, non-autocommit.')
    cutoff=normalize_cutoff(year,cutoff)
    try:
        with conn.cursor() as cur:
            cur.execute("SET LOCAL lock_timeout = '10s'")
            cur.execute("SET LOCAL statement_timeout = '120s'")
            cur.execute('LOCK TABLE public.budget_master IN EXCLUSIVE MODE')
            cur.execute('LOCK TABLE public.unit_entity,public.biro IN SHARE MODE')
            tables=sorted({x for s in m.SPECS.values() for x in s[:2]})
            cur.execute('LOCK TABLE '+', '.join('public.'+t for t in tables)+' IN SHARE ROW EXCLUSIVE MODE')
            cur.execute('LOCK TABLE public.budget_request,public.approval_decision IN SHARE MODE')
            before=r.load_master(cur,year)
        report=prepare(conn,blob,year,cutoff)
        if not report['ready'] or report['fingerprint']!=expected:
            raise r.RefreshError('Preview berubah, tidak ada perubahan, atau terdapat blocking error.')
        budget_names=m.budget_ci_names(blob,r.ACTIVE_ENTITIES) if report['budget'] is not None else None
        added=m.apply(conn,blob,report['master']['fingerprint'],budget_names) if report['master']['has_changes'] else {}
        updated=inserted=0
        if report['budget'] is not None:
            bblob=p.budget_blob(blob)
            with conn.cursor() as cur:
                actual=r.load_master(cur,year)
            rows,issues,notes,counts=r.read_excel(bblob,daily=True)
            actual_plan=budget_plan(rows,issues,notes,counts,actual,year,0)
            expected_plan=report['budget']
            if actual_plan['errors'] or actual_plan['counts']!=expected_plan['counts'] or actual_plan['changes']!=expected_plan['changes'] or actual_plan['after']!=expected_plan['after'] or canonical(actual_plan,actual)!=canonical(expected_plan,project(before,report['master'])):
                raise r.RefreshError('Rencana budget setelah master INSERT berbeda; rollback.')
            if expected_plan['changes']:
                daily=r.prepare(conn,bblob,year,cutoff)
                if not daily['ready'] or daily['changes']!=expected_plan['changes']:
                    raise r.RefreshError('Rencana UPDATE berubah.')
                updated=r.apply(conn,bblob,year,cutoff,daily['fingerprint'])
            if expected_plan['inserts']:
                pos=p.prepare(conn,blob,year,cutoff)
                if not pos['ready'] or canonical(pos,actual)!=canonical(expected_plan,project(before,report['master'])):
                    raise r.RefreshError('Rencana INSERT berubah.')
                inserted=p.apply(conn,blob,year,cutoff,pos['fingerprint'])
            if updated!=report['summary']['budget_updates'] or inserted!=report['summary']['budget_inserts']:
                raise r.RefreshError('Jumlah perubahan tidak cocok.')
            with conn.cursor() as cur:
                final=r.load_master(cur,year)[5]
            expected_old={x['budget_id']:dict(x) for x in before[5]}
            for change in expected_plan['changes']:
                expected_old[change['budget_id']].update(change['after'])
            if len(final)!=report['summary']['budget_after'] or any(expected_old[x['budget_id']]!=x for x in final if x['budget_id'] in expected_old) or not set(expected_old)<= {x['budget_id'] for x in final}:
                raise r.RefreshError('Rekonsiliasi existing budget gagal.')
            from collections import Counter
            new_rows=[x for x in final if x['budget_id'] not in expected_old]
            expected_records=Counter(x['key']+tuple(x['amounts'][k] for k in r.AMOUNTS) for x in actual_plan['inserts'])
            if Counter(r.budget_key(x)+tuple(x[k] for k in r.AMOUNTS) for x in new_rows)!=expected_records or any(sum((x[k] for x in final),r.ZERO)!=expected_plan['after'][k] for k in r.AMOUNTS):
                raise r.RefreshError('Rekonsiliasi INSERT atau nominal gagal.')
        return dict(master_added=added,budget_updated=updated,budget_inserted=inserted)
    except BaseException:
        conn.rollback()
        raise


def main():
    import psycopg2
    from dotenv import load_dotenv
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('mode',choices=['preview']); parser.add_argument('excel',type=Path)
    parser.add_argument('--year',type=int,required=True); parser.add_argument('--cutoff',required=True)
    parser.add_argument('--report',type=Path,default=Path('integrated_preview.json'))
    a=parser.parse_args(); load_dotenv('.env',override=True); os.umask(0o077)
    conn=psycopg2.connect(os.environ['DATABASE_URL'],connect_timeout=15)
    try:
        conn.set_session(readonly=True,isolation_level='REPEATABLE READ')
        report=prepare(conn,a.excel.read_bytes(),a.year,a.cutoff)
        a.report.write_text(json.dumps(report,default=str,ensure_ascii=False,indent=2),encoding='utf-8')
        print(json.dumps({k:report[k] for k in ('version','summary','blocking_count','ready','fingerprint')},indent=2,ensure_ascii=False))
        print('Report:',a.report)
    finally:
        conn.rollback(); conn.close()

if __name__=='__main__': main()
