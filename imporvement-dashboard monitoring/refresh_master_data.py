"""SILOG-CLEAN master synchronization V1 (standalone).
Preview is read-only. apply() is additive only, caller owns transaction.
Target remaps are BLOCKED until approval impact rules are implemented.
CLI intentionally supports preview only; no production publish command.
"""
import argparse
import hashlib
import json
import math
import os
import re
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile
from openpyxl import load_workbook

SPECS = {
    'MASTER CI': ('commitment_item', 'master_ci', 'commitment_item_id', 'commitment_item_code', 'master_ci_id', 'from_gl_account', 'to_gl_account', 'target_commitment_item_id', ('From G/L Account', 'To G/L Account', 'Target Commitment item'), True),
    'MASTER FC': ('funds_center', 'master_fc', 'funds_center_id', 'funds_center_code', 'master_fc_id', 'from_cost_center', 'to_cost_center', 'target_funds_center_id', ('From Cost Center', 'To Cost Center', 'Target Funds Center'), False),
    'MASTER FUND': ('fund', 'master_fund', 'fund_id', 'fund_code', 'master_fund_id', 'from_profit_center', 'to_profit_center', 'target_fund_id', ('From Profit Center', 'To Profit Center', 'Target Fund'), False),
}
ENTITIES = {'BUBI','IKN','KANTOR PUSAT SILOG','LOGISTIK','VUBA','VULS'}
MAX_BYTES = 20*1024*1024
MAX_ROWS = 200000
class MasterError(ValueError): pass

def norm_header(v): return ' '.join(str(v or '').upper().split())
def code(v, numeric=False, fmt=None):
    if isinstance(v,bool) or v is None: raise MasterError('Kode kosong/tidak valid')
    if isinstance(v,(int,float)):
        if not math.isfinite(v) or int(v)!=v or v<0 or v>=10**15:
            raise MasterError('Kode numerik tidak utuh atau melebihi presisi Excel; gunakan teks')
        s=str(int(v))
        if fmt and re.fullmatch(r'0+',fmt): s=s.zfill(len(fmt))
    elif isinstance(v,str): s=v.strip().upper()
    else: raise MasterError('Tipe kode tidak valid')
    if not re.fullmatch(r'[0-9]+' if numeric else r'[A-Z0-9]+',s):
        raise MasterError('Format kode tidak valid; gunakan kode asli SAP')
    if len(s)>100: raise MasterError('Kode terlalu panjang')
    return s

def bounds(lo,hi,numeric):
    a,b=(int(lo),int(hi)) if numeric else (lo,hi)
    if a>b: raise MasterError('From lebih besar daripada To')
    return a,b

def issue(kind,sheet,message,**kw): return dict(kind=kind,sheet=sheet,message=message,**kw)

def read_excel(blob):
    if not blob or len(blob)>MAX_BYTES: raise MasterError('File kosong atau melebihi 20 MB')
    with ZipFile(BytesIO(blob)) as z:
        if sum(x.file_size for x in z.infolist())>200*1024*1024: raise MasterError('Ukuran workbook setelah ekstraksi terlalu besar')
    wb=load_workbook(BytesIO(blob),read_only=True,data_only=False)
    sheets={}; errors=[]; warnings=[]; ignored=[]
    try:
        for ws in wb:
            name=norm_header(ws.title)
            if name not in SPECS:
                ignored.append(ws.title); continue
            if name in sheets:
                errors.append(issue('duplicate_sheet',name,'Nama sheet master duplikat')); continue
            data=[]; sheets[name]=data
            if ws.max_row and ws.max_row>MAX_ROWS+1: raise MasterError('Sheet master terlalu banyak baris')
            if ws.max_column and ws.max_column>100: raise MasterError('Sheet master terlalu banyak kolom')
            rows=ws.iter_rows(); header=next(rows,())
            if tuple(norm_header(c.value) for c in header[:3])!=tuple(norm_header(x) for x in SPECS[name][-2]) or any(c.value is not None for c in header[3:]):
                errors.append(issue('header',name,'Header harus sesuai tiga kolom mapping SAP')); continue
            for line,row in enumerate(rows,2):
                if line>MAX_ROWS+1: raise MasterError('Sheet master terlalu banyak baris')
                if all(c.value is None or isinstance(c.value,str) and not c.value.strip() for c in row): continue
                try:
                    if len(row)<3 or any(c.value is not None for c in row[3:]): raise MasterError('Baris harus berisi tiga kolom mapping')
                    if any(c.data_type in ('f','e') for c in row[:3]): raise MasterError('Formula/error Excel tidak diizinkan sebagai kode')
                    lo,hi,target=[code(c.value,SPECS[name][-1],c.number_format) for c in row[:3]]
                    bounds(lo,hi,SPECS[name][-1]); data.append((line,lo,hi,target))
                except MasterError as e: errors.append(issue('invalid_row',name,str(e),line=line))
            if not data: warnings.append(issue('empty_sheet',name,'Tidak ada mapping valid; data lama dipertahankan'))
        if not sheets: warnings.append(issue('no_master_sheet',None,'Tidak ada sheet master; tidak ada sinkronisasi'))
    finally: wb.close()
    return sheets,errors,warnings,ignored

def snapshot(cur):
    cur.execute('SELECT unit_entity FROM public.unit_entity ORDER BY entity_id')
    entities=[norm_header(r[0]) for r in cur.fetchall()]
    if len(entities)!=6 or set(entities)!=ENTITIES: raise MasterError('Target harus memiliki enam Entity aktif SILOG-CLEAN')
    result={}
    for name,s in SPECS.items():
        t,m,tid,tc,mid,lo,hi,mt,_,_=s
        extra=', commitment_item_name' if name=='MASTER CI' else ''
        cur.execute(f'SELECT {tid}, {tc}{extra} FROM public.{t} ORDER BY {tid}')
        targets=cur.fetchall()
        cur.execute(f'SELECT {mid}, {lo}, {hi}, {mt} FROM public.{m} ORDER BY {mid}')
        result[name]={'targets':targets,'mappings':cur.fetchall()}
    return {'entities':entities,'masters':result}

def plan(blob, state):
    sheets,errors,warnings,ignored=read_excel(blob)
    summary={}; inserts=[]; remaps=[]
    for name,s in SPECS.items():
        if name not in sheets: continue
        numeric=s[-1]; db=state['masters'][name]; targets={}; by_id={}; existing={}; intervals=[]; incoming={}
        counts=dict(raw_valid=len(sheets[name]),existing_targets=len(db['targets']),existing_mappings=len(db['mappings']),new_targets=0,new_mappings=0,unchanged=0,duplicates=0,changed_targets=0,not_in_file=0)
        summary[name]=counts
        for row in db['targets']:
            try:
                k=code(row[1],numeric)
                if k in targets: raise MasterError('Kode target database ambigu setelah normalisasi')
                targets[k]=row[0]; by_id[row[0]]=k
            except MasterError as e: errors.append(issue('db_target',name,str(e),target_id=row[0]))
        for mid,lo,hi,tid in db['mappings']:
            try:
                a,b=bounds(code(lo,numeric),code(hi,numeric),numeric)
                target=by_id[tid]
                if (a,b) in existing: raise MasterError('Rentang existing ambigu setelah normalisasi')
                existing[a,b]=(mid,target); intervals.append((a,b,'DB',mid))
            except (MasterError,KeyError) as e: errors.append(issue('db_mapping',name,str(e),mapping_id=mid))
        new_targets=set()
        for line,lo,hi,target in sheets[name]:
            a,b=bounds(lo,hi,numeric); key=(a,b)
            if key in incoming:
                if incoming[key]==target: counts['duplicates']+=1; warnings.append(issue('duplicate',name,'Duplikat identik diabaikan',line=line))
                else: errors.append(issue('conflict',name,'Rentang sama memiliki target berbeda',line=line,source_from=lo,source_to=hi))
                continue
            incoming[key]=target
            if key in existing:
                mid,old=existing[key]
                if old==target: counts['unchanged']+=1
                else:
                    counts['changed_targets']+=1; remaps.append(dict(sheet=name,line=line,mapping_id=mid,source_from=lo,source_to=hi,old_target=old,new_target=target))
                    errors.append(issue('target_change_hold',name,'Perubahan target ditahan sampai aturan dampak approval disetujui',line=line,mapping_id=mid))
                continue
            intervals.append((a,b,'EXCEL',line))
            if target not in targets: new_targets.add(target)
            inserts.append(dict(sheet=name,line=line,source_from=lo,source_to=hi,target=target))
            counts['new_mappings']+=1
        # Resolver returns ambiguity even when two overlapping rows point to the same target.
        # Compare inclusive numeric CI bounds and ASCII uppercase lexical FC/Fund bounds.
        active=None
        for iv in sorted(intervals):
            if active is not None and iv[0]<=active[1]:
                errors.append(issue('overlap',name,'Rentang mapping tumpang tindih (termasuk target yang sama)',first=list(active),second=list(iv)))
            if active is None or iv[1]>active[1]: active=iv
        counts['new_targets']=len(new_targets)
        counts['not_in_file']=len(set(existing)-set(incoming))
        if counts['not_in_file']: warnings.append(issue('not_in_file',name,'Mapping lama yang tidak tercakup tetap dipertahankan',count=counts['not_in_file']))
    payload=dict(version='MASTER_SYNC_V1_ADDITIVE',file_sha256=hashlib.sha256(blob).hexdigest(),state=state,summary=summary,inserts=inserts,remaps=remaps,errors=errors,warnings=warnings,ignored_sheets=ignored)
    fingerprint=hashlib.sha256(json.dumps(payload,sort_keys=True,ensure_ascii=False,default=str).encode()).hexdigest()
    return {k:v for k,v in payload.items() if k!='state'} | dict(fingerprint=fingerprint,ready=not errors and bool(inserts),blocking_count=len(errors))

def prepare(conn,blob):
    """Read-only operations. Caller should use readonly REPEATABLE READ transaction."""
    with conn.cursor() as cur: return plan(blob,snapshot(cur))

def apply(conn,blob,expected_fingerprint):
    """Additive writes only. Caller MUST rollback on error and owns commit.
    Use fresh READ COMMITTED transaction; no preceding queries. No target remaps.
    Do not call on live DB during V1 test; sequence values are not rolled back.
    """
    if conn.autocommit: raise MasterError('Transaksi non-autocommit wajib')
    with conn.cursor() as cur:
        cur.execute('SET LOCAL lock_timeout = \'10s\'')
        cur.execute('LOCK TABLE public.unit_entity IN SHARE MODE')
        tables=sorted({x for s in SPECS.values() for x in s[:2]})
        cur.execute('LOCK TABLE '+', '.join('public.'+t for t in tables)+' IN SHARE ROW EXCLUSIVE MODE')
        state=snapshot(cur); result=plan(blob,state)
        if result['fingerprint']!=expected_fingerprint: raise MasterError('Preview berubah; lakukan preview ulang')
        if result['errors']: raise MasterError('Publish diblokir oleh validasi master')
        added={n:dict(targets=0,mappings=0) for n in SPECS}
        for name,s in SPECS.items():
            t,m,tid,tc,mid,lo,hi,mt,_,numeric=s
            targets={code(r[1],numeric):r[0] for r in state['masters'][name]['targets']}
            for row in (r for r in result['inserts'] if r['sheet']==name):
                target=row['target']
                if target not in targets:
                    cur.execute(f'INSERT INTO public.{t} ({tc}) VALUES (%s) RETURNING {tid}',(target,))
                    targets[target]=cur.fetchone()[0]; added[name]['targets']+=1
                cur.execute(f'INSERT INTO public.{m} ({lo},{hi},{mt}) VALUES (%s,%s,%s) RETURNING {mid}',(row['source_from'],row['source_to'],targets[target]))
                if cur.fetchone() is None: raise MasterError('INSERT mapping gagal')
                added[name]['mappings']+=1
        for name,counts in result['summary'].items():
            if added[name]!={'targets':counts['new_targets'],'mappings':counts['new_mappings']}: raise MasterError('Rekonsiliasi jumlah INSERT gagal')
        return added

def main():
    p=argparse.ArgumentParser(description='SILOG master preview (read-only)')
    p.add_argument('command',choices=['preview']); p.add_argument('file'); p.add_argument('--report',default='master_preview.json'); args=p.parse_args()
    from dotenv import load_dotenv
    import psycopg2
    load_dotenv(Path(__file__).resolve().parent/'.env',override=True)
    conn=None
    try:
        conn=psycopg2.connect(os.environ['DATABASE_URL'],connect_timeout=15)
        conn.set_session(readonly=True,isolation_level='REPEATABLE READ')
        result=prepare(conn,Path(args.file).read_bytes())
        Path(args.report).write_text(json.dumps(result,indent=2,ensure_ascii=False,default=str),encoding='utf-8')
        print(json.dumps({k:result[k] for k in ('summary','ignored_sheets','blocking_count','ready','fingerprint')},indent=2,ensure_ascii=False))
        print('Report:',args.report)
        if result['errors']: print('BLOCKED — lihat errors pada report')
        elif not result['ready']: print('Tidak ada perubahan master')
        else: print('Ada rencana penambahan; belum ada perubahan database')
    except Exception as e:
        # Avoid printing connection strings or credentials from driver exceptions.
        print('ERROR:',str(e) if isinstance(e,MasterError) else type(e).__name__)
        raise SystemExit(1) from None
    finally:
        if conn is not None: conn.rollback(); conn.close()
if __name__=='__main__': main()
