"""SILOG daily NRM refresh. No writes on import or preview.
Only existing budget_master rows are updated; exceptions block the entire refresh.
"""
from collections import Counter
from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from io import BytesIO
from hashlib import sha256
import re
from zipfile import ZipFile, BadZipFile
from zoneinfo import ZoneInfo
from openpyxl import load_workbook

JAKARTA = ZoneInfo("Asia/Jakarta")
ENTITIES = ("KANTOR PUSAT SILOG", "LOGISTIK", "BUBI", "IKN", "VUBA", "VUDS", "VULS")
AMOUNTS = ("current_budget", "consumable_budget", "consumed_budget", "available_amount")
KEYS = ("budget_year", "entity_id", "biro_id", "funds_center_id", "commitment_item_id", "budget_scope")
MAX_UPLOAD = 20 * 1024 * 1024
MAX_ROWS = 200000
ZERO = Decimal("0.00")

class RefreshError(ValueError):
    pass

def code(x):
    if x is None:
        return ""
    return str(x).strip().removesuffix(".0").upper()

def text(x):
    return " ".join(str(x or "").upper().split())

def biro_code(x):
    c = code(x)
    return c.zfill(3) if c.isdigit() and len(c) <= 3 else c

def money(x):
    """Parse SAP numeric cells, Indonesian text, and explicit dash as zero."""
    if x is None or isinstance(x, bool):
        raise RefreshError("Nominal kosong atau tidak valid.")
    if isinstance(x, str):
        s = x.strip()
        if s == "-":
            return ZERO
        if not s:
            raise RefreshError("Nominal kosong.")
        if "," in s:
            if not re.fullmatch(r"[+-]?(?:\d+|\d{1,3}(?:\.\d{3})+),\d+", s):
                raise RefreshError("Format nominal tidak valid.")
            s = s.replace(".", "").replace(",", ".")
        elif re.fullmatch(r"[+-]?\d{1,3}(?:\.\d{3})+", s):
            # Indonesian text with thousands separator and no decimals.
            s = s.replace(".", "")
        elif not re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
            raise RefreshError("Format nominal tidak valid.")
    else:
        s = str(x)
    try:
        d = Decimal(s)
        if not d.is_finite() or abs(d) >= Decimal("1000000000000000000") or d != d.quantize(Decimal(".01")):
            raise RefreshError("Nominal di luar presisi numeric(20,2).")
        return d.quantize(Decimal(".01"))
    except InvalidOperation as e:
        raise RefreshError("Nominal tidak valid.") from e

def parse_cutoff(value, year):
    try:
        if not isinstance(value, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}(?::\d{2})?)?", value):
            raise ValueError()
        dt = datetime.fromisoformat(value)
        if dt.tzinfo is not None or dt.year != year:
            raise ValueError()
        dt = dt.replace(tzinfo=JAKARTA)
        # Date-only SAP position means conservative start of day (00:00 WIB).
        if dt > datetime.now(JAKARTA):
            raise ValueError()
        return dt
    except (TypeError, ValueError) as e:
        raise RefreshError("Tanggal posisi data harus valid, tidak di masa depan, dan sesuai tahun anggaran.") from e

def read_excel(blob):
    if not blob or len(blob) > MAX_UPLOAD:
        raise RefreshError("File kosong atau melebihi batas 20 MB.")
    try:
        with ZipFile(BytesIO(blob)) as z:
            if sum(i.file_size for i in z.infolist()) > 150*1024*1024 or len(z.infolist()) > 2000:
                raise RefreshError("Struktur Excel terlalu besar.")
            if "xl/vbaProject.bin" in z.namelist():
                raise RefreshError("File bermakro tidak didukung.")
        wb = load_workbook(BytesIO(blob), read_only=True, data_only=True, keep_links=False)
    except (BadZipFile, OSError, ValueError, KeyError) as e:
        raise RefreshError("File bukan workbook .xlsx yang valid.") from e
    rows, issues, notes = [], [], []
    counters = Counter()
    def issue(sheet, row, msg):
        issues.append(f"{sheet} baris {row}: {msg}")
    try:
        sheets = {}
        for ws in wb.worksheets:
            name = text(ws.title)
            if name in sheets:
                raise RefreshError("Nama sheet Entity duplikat.")
            sheets[name] = ws
        if set(sheets) != set(ENTITIES):
            raise RefreshError("Workbook harus berisi tepat tujuh sheet Entity SILOG. Kurang: " +
                               ", ".join(sorted(set(ENTITIES)-set(sheets))) +
                               "; tambahan: " + ", ".join(sorted(set(sheets)-set(ENTITIES))))
        for name in ENTITIES:
            ws = sheets[name]
            if ws.max_row > MAX_ROWS or ws.max_column > 9:
                raise RefreshError(f"{name}: dimensi sheet tidak sesuai format 8–9 kolom.")
            it = ws.iter_rows(min_col=1,max_col=9,values_only=True)
            h = next(it, ())
            next(it, ())
            expected = ("FUNDS CENTER/COMMITMENT ITEM","CONSUMABLE BUDGET","CONSUMED BUDGET","AVAILABLE AMOUNT","CURRENT BUDGET","COMMITMENT/ACTUALS")
            if tuple(text(v) for v in h[2:8]) != expected:
                raise RefreshError(f"{name}: judul kolom SAP tidak sesuai format existing.")
            active_biro = None
            fc = None
            for n, r in enumerate(it,3):
                if not any(v is not None and str(v).strip() for v in r):
                    continue
                counters["raw"] += 1
                if counters["raw"] > MAX_ROWS:
                    raise RefreshError("Jumlah baris melebihi batas processing.")
                b = biro_code(r[0])
                detail = str(r[2] or "").strip().split(maxsplit=1)
                if not b or not detail:
                    issue(name,n,"Kode Biro atau rincian kosong.")
                    continue
                c = code(detail[0])
                if b != active_biro:
                    active_biro,fc = b,None
                if biro_code(c) == b:
                    fc = None
                    counters["parent"] += 1
                    continue
                if c.startswith("S"):
                    fc = c
                    counters["fc"] += 1
                    continue
                counters["ci"] += 1
                if not c.isdigit():
                    issue(name,n,"Kode Commitment Item tidak valid.")
                    continue
                try:
                    values = dict(zip(AMOUNTS, (money(r[i]) for i in (6,3,4,5))))
                    if any(isinstance(r[i],str) and r[i].strip()=="-" for i in (6,3,4,5)):
                        counters["dash_rows"] += 1
                    if min(values.values()) < ZERO:
                        raise RefreshError("Nominal negatif; perlu keputusan bisnis, tidak diubah menjadi nol.")
                    if values["consumable_budget"] > values["current_budget"]:
                        raise RefreshError("Consumable melebihi Current Budget.")
                    if values["available_amount"] != values["consumable_budget"] - values["consumed_budget"]:
                        raise RefreshError("Available tidak sama dengan Consumable - Consumed.")
                    if r[8] is not None and str(r[8]).strip():
                        try:
                            if money(r[8]) != values["current_budget"]-values["consumable_budget"]:
                                notes.append(f"{name} baris {n}: SISA berbeda dari Current - Consumable (kolom pendukung).")
                        except RefreshError:
                            notes.append(f"{name} baris {n}: SISA tidak terbaca (kolom pendukung).")
                except RefreshError as exc:
                    issue(name,n,f"CI {c}: {exc}")
                    continue
                rows.append(dict(entity=name,biro=b,fc=fc,ci=c,line=n,**values))
        if not rows:
            issues.append("Tidak ada rincian anggaran valid.")
        if counters["dash_rows"]:
            notes.append(f"{counters['dash_rows']} rincian memiliki tanda '-' yang diperlakukan sebagai nol; pastikan sesuai konvensi SAP.")
        return rows,issues,notes,dict(counters)
    finally:
        wb.close()

def fetch(cur,sql,args=()):
    cur.execute(sql,args)
    names = [d[0] for d in cur.description]
    return [dict(zip(names,r)) for r in cur.fetchall()]

def unique_map(rows, key, val):
    result = {}
    for r in rows:
        k,v = key(r),r[val]
        if k in result and result[k]!=v:
            raise RefreshError("Master data memiliki mapping ambigu.")
        result[k]=v
    return result

def load_master(cur,year):
    ents = unique_map(fetch(cur,"SELECT entity_id,unit_entity FROM public.unit_entity"),lambda r:text(r["unit_entity"]),"entity_id")
    biros = unique_map(fetch(cur,"SELECT biro_id,entity_id,biro_code FROM public.biro"),lambda r:(r["entity_id"],biro_code(r["biro_code"])),"biro_id")
    fcs = unique_map(fetch(cur,"SELECT funds_center_id,funds_center_code FROM public.funds_center"),lambda r:code(r["funds_center_code"]),"funds_center_id")
    cis = unique_map(fetch(cur,"SELECT commitment_item_id,commitment_item_code FROM public.commitment_item"),lambda r:code(r["commitment_item_code"]),"commitment_item_id")
    ranges = []
    for r in fetch(cur,"SELECT from_gl_account,to_gl_account,target_commitment_item_id FROM public.master_ci"):
        lo,hi = code(r["from_gl_account"]),code(r["to_gl_account"])
        if lo.isdigit() and hi.isdigit() and int(lo)<=int(hi):
            ranges.append((int(lo),int(hi),r["target_commitment_item_id"]))
    old = fetch(cur,"SELECT budget_id,"+",".join(KEYS+AMOUNTS)+" FROM public.budget_master WHERE budget_year=%s ORDER BY budget_id",(year,))
    return ents,biros,fcs,cis,ranges,old

def budget_key(r):
    return tuple(r[k] for k in KEYS)

def compare(rows,issues,notes,counts,master,year):
    ents,biros,fcs,cis,ranges,old=master
    errors=list(issues)
    old_by={}
    for r in old:
        key=budget_key(r)
        if key in old_by:
            errors.append(f"Business key duplikat pada database: Budget ID {old_by[key]['budget_id']} dan {r['budget_id']}.")
        old_by[key]=r
    mapped={}
    new_count=0
    unmapped=0
    for r in rows:
        e=ents.get(r["entity"])
        b=biros.get((e,r["biro"]))
        f=fcs.get(r["fc"]) if r["fc"] else None
        c=cis.get(r["ci"])
        if c is None:
            candidates={t for lo,hi,t in ranges if lo<=int(r["ci"])<=hi}
            if len(candidates)==1:
                c=next(iter(candidates))
            elif len(candidates)>1:
                errors.append(f"{r['entity']} baris {r['line']}: mapping CI ambigu.")
        if e is None or b is None or c is None or (r["fc"] and f is None):
            unmapped+=1
            errors.append(f"{r['entity']} baris {r['line']}: mapping tidak lengkap (Biro {r['biro']}, FC {r['fc'] or '-'}, CI {r['ci']}).")
            continue
        key=(year,e,b,f,c,"FC_CI" if r["fc"] else "CI_ONLY")
        if key in mapped:
            errors.append(f"{r['entity']} baris {r['line']}: business key duplikat setelah mapping.")
            continue
        mapped[key]=r
        if key not in old_by:
            new_count+=1
            errors.append(f"{r['entity']} baris {r['line']}: pos anggaran belum ada di budget_master.")
    missing=set(old_by)-set(mapped)
    if missing:
        errors.append(f"{len(missing)} posisi database tidak ditemukan dalam data valid Excel. Contoh ID: "+
                      ", ".join(str(old_by[k]["budget_id"]) for k in sorted(missing,key=str)[:10]))
    if not old:
        errors.append("Tahun anggaran belum memiliki posisi existing.")
    changes=[]
    matched=0
    for key,r in mapped.items():
        old_r=old_by.get(key)
        if not old_r:
            continue
        matched+=1
        before={col:Decimal(str(old_r[col])) for col in AMOUNTS}
        after={col:r[col] for col in AMOUNTS}
        if before!=after:
            changes.append(dict(budget_id=old_r["budget_id"],key=key,before=before,after=after,
                                entity=r["entity"],biro=r["biro"],ci=r["ci"]))
    totals_before={c:sum((Decimal(str(r[c])) for r in old),ZERO) for c in AMOUNTS}
    # Only comparable matched rows; cannot claim totals for incomplete workbook.
    totals_after={c:sum((r[c] for k,r in mapped.items() if k in old_by),ZERO) for c in AMOUNTS}
    full = not errors and len(old)==matched
    return dict(ready=full,errors=errors,notes=notes,counts=dict(counts,existing=len(old),matched=matched,
                changed=len(changes),unchanged=matched-len(changes),new=new_count,missing=len(missing),unmapped=unmapped),
                before=totals_before,after=totals_after,changes=changes)

def fingerprint(result):
    """Detect changed preview, including identities and values."""
    # Full snapshot digest is added by prepare.
    return result["fingerprint"]

def prepare(conn,blob,year,cutoff,lock=False):
    rows,issues,notes,counts=read_excel(blob)
    with conn.cursor() as cur:
        if lock:
            # Conflicts with approval's SELECT FOR UPDATE and any writes; ordinary reads allowed.
            cur.execute("SET LOCAL lock_timeout = '10s'")
            cur.execute("LOCK TABLE public.budget_master IN EXCLUSIVE MODE")
            cur.execute("LOCK TABLE public.unit_entity,public.biro,public.funds_center,public.commitment_item,public.master_ci IN SHARE MODE")
        master=load_master(cur,year)
        result=compare(rows,issues,notes,counts,master,year)
        # A newer SILOG approval may not be contained in this SAP export.
        cur.execute("""SELECT COUNT(*) FROM public.approval_decision ad
            JOIN public.budget_request br ON br.request_id=ad.request_id
            JOIN public.budget_master bm ON bm.budget_id=br.budget_id
            WHERE bm.budget_year=%s AND ad.decision IN ('Approve','Open Budget','Approve with Reallocation')
              AND ad.decision_date>=%s""",(year,cutoff))
        late=cur.fetchone()[0]
        if late:
            result["errors"].append(f"{late} keputusan approval pada/setelah batas posisi data. Karena jam penarikan tidak diketahui, refresh tanggal yang sama diblokir; gunakan data SAP terverifikasi dengan tanggal posisi yang lebih baru.")
            result["ready"]=False
        result["fingerprint"]=sha256(repr((tuple(sorted(m.items(),key=str) for m in master[:4]), sorted(master[4]), master[5], result["changes"], late)).encode()).hexdigest()
        return result

def apply(conn,blob,year,cutoff,expected):
    """Caller must use transaction and commit only after success."""
    result=prepare(conn,blob,year,cutoff,lock=True)
    if not result["ready"] or fingerprint(result)!=expected:
        raise RefreshError("Data database/mapping berubah atau validasi gagal. Proses ulang file sebelum konfirmasi.")
    with conn.cursor() as cur:
        for row in result["changes"]:
            cur.execute("""UPDATE public.budget_master
                SET current_budget=%s,consumable_budget=%s,consumed_budget=%s,available_amount=%s
                WHERE budget_id=%s AND budget_year=%s""",
                tuple(row["after"][c] for c in AMOUNTS)+(row["budget_id"],year))
            if cur.rowcount != 1:
                raise RefreshError("Posisi anggaran berubah. Seluruh update dibatalkan.")
    return len(result["changes"])
