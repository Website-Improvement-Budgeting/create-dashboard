"""SILOG-CLEAN master synchronization V2 (standalone).
Preview is read-only. apply() does a full sync per uploaded MASTER sheet (the SAP sheet is
the source of truth): add, update target, delete missing (guarded), caller owns transaction.
MASTER CI accepts an optional 4th column with the Commitment Item name.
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

NAME_HEADERS = {'COMMITMENT ITEM NAME','NAMA COMMITMENT ITEM','NAMA CI','CI NAME','COMMITMENT ITEM DESCRIPTION','DESKRIPSI COMMITMENT ITEM'}
NAME_MAX = 255
DELETE_GUARD = 0.10  # Full sync blocks when more than 10% of existing mappings would be deleted.

def ci_name(v):
    """Optional CI name. Empty means no name; never an error unless too long."""
    if v is None: return None
    s=' '.join(str(v).split())
    if not s: return None
    if len(s)>NAME_MAX: raise MasterError(f'Nama Commitment Item melebihi {NAME_MAX} karakter')
    return s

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
            # MASTER CI may carry an optional 4th column with the Commitment Item name.
            has_name=name=='MASTER CI' and len(header)>3 and norm_header(header[3].value) in NAME_HEADERS
            width=4 if has_name else 3
            if tuple(norm_header(c.value) for c in header[:3])!=tuple(norm_header(x) for x in SPECS[name][-2]) or any(c.value is not None for c in header[width:]):
                hint=' (+ kolom opsional "Nama Commitment Item")' if name=='MASTER CI' else ''
                errors.append(issue('header',name,'Header harus sesuai tiga kolom mapping SAP'+hint)); continue
            for line,row in enumerate(rows,2):
                if line>MAX_ROWS+1: raise MasterError('Sheet master terlalu banyak baris')
                if all(c.value is None or isinstance(c.value,str) and not c.value.strip() for c in row): continue
                try:
                    if len(row)<3 or any(c.value is not None and not (isinstance(c.value,str) and not c.value.strip()) for c in row[width:]): raise MasterError('Baris berisi kolom di luar format mapping')
                    if any(c.data_type in ('f','e') for c in row[:width]): raise MasterError('Formula/error Excel tidak diizinkan')
                    lo,hi,target=[code(c.value,SPECS[name][-1],c.number_format) for c in row[:3]]
                    nm=ci_name(row[3].value) if has_name and len(row)>3 else None
                    bounds(lo,hi,SPECS[name][-1]); data.append((line,lo,hi,target,nm))
                except MasterError as e: errors.append(issue('invalid_row',name,str(e),line=line))
            if not data: warnings.append(issue('empty_sheet',name,'Tidak ada mapping valid; data lama dipertahankan'))
        if not sheets: warnings.append(issue('no_master_sheet',None,'Tidak ada sheet master; tidak ada sinkronisasi'))
    finally: wb.close()
    return sheets,errors,warnings,ignored

def budget_ci_names(blob, entities):
    """CI codes (and names from column C) that appear on SAP NRM entity sheets.
    Mirrors the row classification of refresh_budget_harian.read_excel: parent Biro rows
    and Funds Center rows (S...) are skipped; numeric details are Commitment Items."""
    def bcode(x):
        c=str(x if x is not None else '').strip().removesuffix('.0').upper()
        return c.zfill(3) if c.isdigit() and len(c)<=3 else c
    wanted={norm_header(e) for e in entities}; names={}
    wb=load_workbook(BytesIO(blob),read_only=True,data_only=True,keep_links=False)
    try:
        for ws in wb.worksheets:
            if norm_header(ws.title) not in wanted: continue
            for n,r in enumerate(ws.iter_rows(min_row=3,max_col=3,values_only=True),3):
                if n>MAX_ROWS+2: break
                if not r or len(r)<3: continue
                b=bcode(r[0]); detail=str(r[2] or '').strip().split(maxsplit=1)
                if not b or not detail: continue
                c=bcode(detail[0])
                if c==b or c.startswith('S') or not c.isdigit() or len(c)>50: continue
                try: nm=ci_name(detail[1]) if len(detail)>1 else None
                except MasterError: nm=None
                if c not in names or (names[c] is None and nm): names[c]=nm
    finally: wb.close()
    return names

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

def plan(blob, state, budget_names=None):
    """Full synchronization per uploaded MASTER sheet: the sheet is the source of truth.
    New ranges are added, changed targets are updated, ranges missing from the sheet are
    deleted (blocked when > DELETE_GUARD of existing). Overlap is checked inside the file only.
    Budget requests store their own mapped ids, so history is not affected.
    budget_names: {ci_code: name|None} from NRM sheets; unknown CIs are registered."""
    sheets,errors,warnings,ignored=read_excel(blob)
    summary={}; inserts=[]; remaps=[]; deletes=[]; new_targets={}; file_names={}
    for name,s in SPECS.items():
        if name not in sheets or not sheets[name]: continue
        numeric=s[-1]; db=state['masters'][name]; targets={}; by_id={}; existing={}; incoming={}; intervals=[]
        counts=dict(raw_valid=len(sheets[name]),existing_targets=len(db['targets']),existing_mappings=len(db['mappings']),new_targets=0,new_mappings=0,unchanged=0,duplicates=0,changed_targets=0,deleted=0,not_in_file=0)
        summary[name]=counts
        for row in db['targets']:
            try:
                k=code(row[1],numeric)
                if k in targets: raise MasterError('Kode target database ambigu setelah normalisasi')
                targets[k]=row[0]; by_id[row[0]]=k
            except MasterError as e: errors.append(issue('db_target',name,str(e),target_id=row[0]))
        stale=[]
        for mid,lo,hi,tid in db['mappings']:
            try:
                a,b=bounds(code(lo,numeric),code(hi,numeric),numeric)
                if tid not in by_id: raise MasterError('Target mapping existing tidak ditemukan')
                if (a,b) in existing: raise MasterError('Rentang existing duplikat')
                existing[a,b]=(mid,by_id[tid])
            except MasterError as e:
                # Unusable DB rows are removed by full sync instead of blocking it.
                stale.append(mid); warnings.append(issue('db_mapping_removed',name,str(e)+'; dihapus saat sinkronisasi',mapping_id=mid))
        sheet_new=set()
        for line,lo,hi,target,nm in sheets[name]:
            a,b=bounds(lo,hi,numeric); key=(a,b)
            if nm: file_names.setdefault(target,[]).append((line,nm))
            if key in incoming:
                if incoming[key]==target: counts['duplicates']+=1; warnings.append(issue('duplicate',name,'Duplikat identik diabaikan',line=line))
                else: errors.append(issue('conflict',name,'Rentang sama memiliki target berbeda',line=line,source_from=lo,source_to=hi))
                continue
            incoming[key]=target; intervals.append((a,b,line))
            if target not in targets: sheet_new.add(target)
            if key in existing:
                mid,old=existing[key]
                if old==target: counts['unchanged']+=1
                else:
                    counts['changed_targets']+=1
                    remaps.append(dict(sheet=name,line=line,mapping_id=mid,source_from=lo,source_to=hi,old_target=old,new_target=target))
                continue
            inserts.append(dict(sheet=name,line=line,source_from=lo,source_to=hi,target=target))
            counts['new_mappings']+=1
        # Overlap inside the uploaded sheet (inclusive bounds, even with the same target).
        active=None
        for iv in sorted(intervals):
            if active is not None and iv[0]<=active[1]:
                errors.append(issue('overlap',name,'Rentang mapping di file tumpang tindih',first=[active[0],active[1],'baris',active[2]],second=[iv[0],iv[1],'baris',iv[2]]))
            if active is None or iv[1]>active[1]: active=iv
        gone=[(k,v) for k,v in existing.items() if k not in incoming]
        for (a,b),(mid,old) in sorted(gone,key=lambda x:str(x[0])):
            deletes.append(dict(sheet=name,mapping_id=mid,source_from=str(a),source_to=str(b),old_target=old))
        for mid in stale: deletes.append(dict(sheet=name,mapping_id=mid,source_from=None,source_to=None,old_target=None))
        counts['not_in_file']=len(gone); counts['deleted']=len(gone)+len(stale)
        base=len(db['mappings'])
        if base and counts['deleted']>base*DELETE_GUARD:
            errors.append(issue('delete_guard',name,f"{counts['deleted']} dari {base} mapping existing akan dihapus (> {int(DELETE_GUARD*100)}%). Pastikan sheet berisi master lengkap dari SAP.",count=counts['deleted']))
        new_targets[name]=sorted(sheet_new); counts['new_targets']=len(sheet_new)
    # Commitment Item names and CIs that appear on budget sheets.
    ci_db={}; ci_ids={}
    for row in state['masters']['MASTER CI']['targets']:
        try: k=code(row[1],True)
        except MasterError: continue
        ci_db[k]=(row[2] or '').strip() if len(row)>2 else ''; ci_ids[k]=row[0]
    names={}
    for target,items in file_names.items():
        names[target]=items[0][1]
        if len({x[1].upper() for x in items})>1:
            warnings.append(issue('name_conflict','MASTER CI','Satu Commitment Item memiliki beberapa nama di file; nama pertama dipakai',target=target,line=items[0][0]))
    for c,nm in (budget_names or {}).items():
        if nm and c not in names: names[c]=nm
    budget_new=sorted(c for c in (budget_names or {}) if c not in ci_db and c not in new_targets.get('MASTER CI',[]))
    if budget_new:
        new_targets['MASTER CI']=sorted(set(new_targets.get('MASTER CI',[]))|set(budget_new))
    new_ci=[dict(code=c,name=names.get(c),source='MASTER CI' if c in set(new_targets.get('MASTER CI',[]))-set(budget_new) else 'Sheet budget') for c in new_targets.get('MASTER CI',[])]
    name_fills=[dict(code=c,commitment_item_id=ci_ids[c],name=names[c]) for c in sorted(names) if c in ci_db and not ci_db[c]]
    diffs=[dict(code=c,database=ci_db[c],file=names[c]) for c in sorted(names) if c in ci_db and ci_db[c] and ci_db[c].upper()!=names[c].upper()]
    if diffs: warnings.append(issue('name_kept','MASTER CI',f'{len(diffs)} Commitment Item sudah punya nama berbeda di database; nama database dipertahankan',count=len(diffs),samples=diffs[:20]))
    ci_summary=dict(new_from_budget=len(budget_new),name_fills=len(name_fills),names_kept=len(diffs),new_without_name=sum(1 for x in new_ci if not x['name']))
    payload=dict(version='MASTER_SYNC_V2_FULL',file_sha256=hashlib.sha256(blob).hexdigest(),state=state,budget_names=budget_names,summary=summary,inserts=inserts,remaps=remaps,deletes=deletes,new_targets=new_targets,new_ci=new_ci,name_fills=name_fills,ci_summary=ci_summary,errors=errors,warnings=warnings,ignored_sheets=ignored)
    fingerprint=hashlib.sha256(json.dumps(payload,sort_keys=True,ensure_ascii=False,default=str).encode()).hexdigest()
    changes=bool(inserts or remaps or deletes or name_fills or any(new_targets.values()))
    return {k:v for k,v in payload.items() if k not in ('state','budget_names')} | dict(fingerprint=fingerprint,ready=not errors and changes,has_changes=changes,blocking_count=len(errors))

def prepare(conn,blob,budget_names=None):
    """Read-only operations. Caller should use readonly REPEATABLE READ transaction."""
    with conn.cursor() as cur: return plan(blob,snapshot(cur),budget_names)

def apply(conn,blob,expected_fingerprint,budget_names=None):
    """Full-sync writes (INSERT/UPDATE/DELETE on mapping tables, INSERT targets, fill empty
    CI names). Caller MUST rollback on error and owns commit. Fresh READ COMMITTED transaction.
    """
    if conn.autocommit: raise MasterError('Transaksi non-autocommit wajib')
    with conn.cursor() as cur:
        cur.execute('SET LOCAL lock_timeout = \'10s\'')
        cur.execute('LOCK TABLE public.unit_entity IN SHARE MODE')
        tables=sorted({x for s in SPECS.values() for x in s[:2]})
        cur.execute('LOCK TABLE '+', '.join('public.'+t for t in tables)+' IN SHARE ROW EXCLUSIVE MODE')
        state=snapshot(cur); result=plan(blob,state,budget_names)
        if result['fingerprint']!=expected_fingerprint: raise MasterError('Preview berubah; lakukan preview ulang')
        if result['errors']: raise MasterError('Publish diblokir oleh validasi master')
        added={n:dict(targets=0,mappings=0,updated=0,deleted=0) for n in SPECS}
        new_names={x['code']:x['name'] for x in result['new_ci']}
        for name,s in SPECS.items():
            t,m,tid,tc,mid,lo,hi,mt,_,numeric=s
            targets={code(r[1],numeric):r[0] for r in state['masters'][name]['targets']}
            for target in result['new_targets'].get(name,[]):
                if target in targets: raise MasterError('Target baru sudah ada')
                if name=='MASTER CI':
                    cur.execute(f'INSERT INTO public.{t} ({tc}, commitment_item_name) VALUES (%s,%s) RETURNING {tid}',(target,new_names.get(target)))
                else:
                    cur.execute(f'INSERT INTO public.{t} ({tc}) VALUES (%s) RETURNING {tid}',(target,))
                targets[target]=cur.fetchone()[0]; added[name]['targets']+=1
            for row in (x for x in result['deletes'] if x['sheet']==name):
                cur.execute(f'DELETE FROM public.{m} WHERE {mid}=%s',(row['mapping_id'],))
                if cur.rowcount!=1: raise MasterError('DELETE mapping gagal')
                added[name]['deleted']+=1
            for row in (x for x in result['remaps'] if x['sheet']==name):
                cur.execute(f'UPDATE public.{m} SET {mt}=%s WHERE {mid}=%s',(targets[row['new_target']],row['mapping_id']))
                if cur.rowcount!=1: raise MasterError('UPDATE mapping gagal')
                added[name]['updated']+=1
            for row in (x for x in result['inserts'] if x['sheet']==name):
                cur.execute(f'INSERT INTO public.{m} ({lo},{hi},{mt}) VALUES (%s,%s,%s) RETURNING {mid}',(row['source_from'],row['source_to'],targets[row['target']]))
                if cur.fetchone() is None: raise MasterError('INSERT mapping gagal')
                added[name]['mappings']+=1
        filled=0
        for x in result['name_fills']:
            cur.execute("UPDATE public.commitment_item SET commitment_item_name=%s WHERE commitment_item_id=%s AND COALESCE(TRIM(commitment_item_name),'')=''",(x['name'],x['commitment_item_id']))
            if cur.rowcount!=1: raise MasterError('Pengisian nama Commitment Item gagal')
            filled+=1
        for name in SPECS:
            c=result['summary'].get(name)
            exp=dict(targets=len(result['new_targets'].get(name,[])),mappings=c['new_mappings'] if c else 0,updated=c['changed_targets'] if c else 0,deleted=c['deleted'] if c else 0)
            if added[name]!=exp: raise MasterError('Rekonsiliasi jumlah perubahan master gagal')
        added['ci_names']=filled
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
