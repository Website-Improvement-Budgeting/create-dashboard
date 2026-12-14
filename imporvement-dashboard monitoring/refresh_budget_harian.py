"""SILOG daily NRM refresh. No writes on import or preview.
Only valid, matched existing budget_master rows are updated; excluded rows retain old values.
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
# ENTITIES retains legacy parser compatibility; daily NRM accepts only active entities.
DAILY_VALIDATION_MODE = "NRM_DIRECT_CI_DAILY_EXCLUDE"
ENTITIES = ("KANTOR PUSAT SILOG", "LOGISTIK", "BUBI", "IKN", "VUBA", "VUDS", "VULS")
ACTIVE_ENTITIES = tuple(e for e in ENTITIES if e != "VUDS")
AMOUNTS = ("current_budget", "consumable_budget", "consumed_budget", "available_amount")
KEYS = ("budget_year", "entity_id", "biro_id", "funds_center_id", "commitment_item_id", "budget_scope")
MAX_UPLOAD = 20 * 1024 * 1024
MAX_ROWS = 200000
ZERO = Decimal("0.00")
DETAIL_LIMIT = 50
# Structural, mathematical, duplicate and approval errors are blocking.
# Negative nominal, Over Current, unresolved mapping, new or absent positions are warnings.
FINDING_TYPES = {
    "over_current": ("Consumable Budget melebihi Current Budget", "warn"),
    "inconsistent": ("Available Amount tidak konsisten", "block"),
    "invalid": ("Format data tidak valid", "block"),
    "duplicate": ("Duplikasi posisi anggaran", "block"),
    "approval": ("Konflik dengan approval / realokasi", "block"),
    "empty": ("Tidak ada posisi valid untuk diperbarui", "block"),
    "negative": ("Nominal Negatif", "warn"),
    "mapping": ("Mapping Tidak Lengkap", "warn"),
    "new": ("Posisi Anggaran Baru", "warn"),
    "missing": ("Posisi Database Tidak Tercakup", "warn"),
    "sheets": ("Sheet Entity tidak disertakan", "warn"),
}

def finding(kind, message, row=None, **extra):
    row = row or {}
    return dict(kind=kind, message=message,
                entity=row.get("entity"), line=row.get("line"),
                biro=row.get("biro"), fc=row.get("fc"), ci=row.get("ci"),
                budget_id=row.get("budget_id"), **extra)

def summarize_findings(findings):
    groups = []
    for kind, (title, severity) in FINDING_TYPES.items():
        items = [x for x in findings if x["kind"] == kind]
        if items:
            groups.append(dict(kind=kind,title=title,severity=severity,
                               count=len(items),details=items[:DETAIL_LIMIT],
                               truncated=len(items)>DETAIL_LIMIT))
    return groups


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

def read_excel(blob, *, daily=False):
    """Legacy default retained for initial_budget_import; daily prepare opts in."""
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
    def issue(sheet, row, msg, kind="invalid", **identity):
        issues.append(finding(kind,msg,dict(entity=sheet,line=row,**identity)))
    try:
        sheets = {}
        for ws in wb.worksheets:
            name = text(ws.title)
            if name in sheets:
                raise RefreshError("Nama sheet Entity duplikat.")
            sheets[name] = ws
        unknown = set(sheets)-set(ENTITIES)
        if unknown or not sheets:
            raise RefreshError("Nama sheet tidak sesuai Entity SILOG: " + ", ".join(sorted(unknown)))
        for name in (ACTIVE_ENTITIES if daily else ENTITIES):
            if name not in sheets:
                issues.append(finding("sheets","Sheet tidak diunggah. Anggaran existing tetap.",dict(entity=name)))
                continue
            ws = sheets[name]
            if ((ws.max_row is not None and ws.max_row > MAX_ROWS)
                    or (ws.max_column is not None and ws.max_column > 9)):
                raise RefreshError(f"{name}: dimensi sheet tidak sesuai format 8–9 kolom.")
            # Stream actual rows even when the XLSX dimension is absent or understated.
            # Do not force an unbounded pre-scan or silently truncate extra columns.
            ws.reset_dimensions()
            def bounded_rows():
                for index, values in enumerate(ws.iter_rows(values_only=True), 1):
                    if index > MAX_ROWS or len(values) > 9:
                        raise RefreshError(f"{name}: dimensi sheet tidak sesuai format 8–9 kolom.")
                    yield tuple(values) + (None,) * (9-len(values))
            it = bounded_rows()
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
                    negative = min(values.values()) < ZERO
                    over_current = values["consumable_budget"] > values["current_budget"]
                    # Legacy initial-import parser recovers these rows separately.
                    if not daily and over_current:
                        issue(name,n,"Consumable melebihi Current Budget: " +
                              f"{values['consumable_budget']:,.2f} > {values['current_budget']:,.2f}.",
                              "over_current",biro=b,fc=fc,ci=c)
                        continue
                    # Excluded rows stay identifiable for duplicate/coverage checks.
                    if not negative and not (daily and over_current) and values["available_amount"] != values["consumable_budget"] - values["consumed_budget"]:
                        issue(name,n,"Available tidak sama dengan Consumable - Consumed.",
                              "inconsistent",biro=b,fc=fc,ci=c)
                        continue
                    if r[8] is not None and str(r[8]).strip():
                        try:
                            if money(r[8]) != values["current_budget"]-values["consumable_budget"]:
                                notes.append(f"{name} baris {n}: SISA berbeda dari Current - Consumable (kolom pendukung).")
                        except RefreshError:
                            notes.append(f"{name} baris {n}: SISA tidak terbaca (kolom pendukung).")
                except RefreshError as exc:
                    issue(name,n,str(exc),biro=b,fc=fc,ci=c)
                    continue
                row = dict(entity=name,biro=b,fc=fc,ci=c,line=n,excluded_negative=negative,**values)
                if daily:
                    row["excluded_over_current"] = over_current and not negative
                rows.append(row)
        if not rows:
            issues.append(finding("empty","Tidak ada rincian anggaran yang dapat diperiksa."))
        if counters["dash_rows"]:
            notes.append(f"{counters['dash_rows']} rincian memiliki tanda '-' yang diperlakukan sebagai 0.")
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
    findings=list(issues)
    old_by={}
    for r in old:
        key=budget_key(r)
        if key in old_by:
            findings.append(finding("duplicate",f"Business key database duplikat: Budget ID {old_by[key]['budget_id']} dan {r['budget_id']}.",r))
        old_by[key]=r
    mapped={}
    seen_keys=set()
    seen_raw=set()
    excluded_existing=set()
    unmapped=new_count=negative_count=over_current_count=0
    for r in rows:
        if r["entity"] == "VUDS":
            continue
        raw=(r["entity"],r["biro"],r["fc"],r["ci"])
        if raw in seen_raw:
            findings.append(finding("duplicate","Posisi yang sama muncul lebih dari sekali di Excel.",r))
            continue
        seen_raw.add(raw)
        e=ents.get(r["entity"])
        b=biros.get((e,r["biro"]))
        f=fcs.get(r["fc"]) if r["fc"] else None
        c=cis.get(r["ci"])
        # SAP NRM already supplies CI codes; never map these as GL accounts.
        missing_fields=[]
        if e is None: missing_fields.append("Entity tidak ditemukan")
        elif b is None: missing_fields.append("Biro tidak ditemukan pada Entity ini")
        if r["fc"] and f is None: missing_fields.append("Funds Center tidak ditemukan")
        if c is None: missing_fields.append("Commitment Item tidak ditemukan")
        negative=r.get("excluded_negative",False)
        if negative:
            negative_count+=1
            fields=", ".join(col.replace("_"," ").title() for col in AMOUNTS if r[col]<ZERO)
            findings.append(finding("negative",f"{fields} bernilai negatif. Baris dikecualikan.",r))
        over_current = not negative and r["consumable_budget"] > r["current_budget"]
        if over_current:
            over_current_count += 1
            findings.append(finding("over_current",
                f"Consumable melebihi Current Budget: {r['consumable_budget']:,.2f} > {r['current_budget']:,.2f}. Baris dikecualikan.", r))
        if missing_fields:
            unmapped+=1
            findings.append(finding("mapping",". ".join(missing_fields)+". Baris dikecualikan.",r))
            continue
        key=(year,e,b,f,c,"FC_CI" if r["fc"] else "CI_ONLY")
        if key in seen_keys:
            findings.append(finding("duplicate","Business key duplikat setelah mapping.",r))
            continue
        seen_keys.add(key)
        if negative or over_current:
            if key in old_by:
                excluded_existing.add(key)
            continue
        if key not in old_by:
            new_count+=1
            findings.append(finding("new","Kombinasi posisi anggaran belum ada di budget_master. Tidak dibuat otomatis.",r))
            continue
        mapped[key]=r
    # Known excluded positions are covered, but retain their old amounts. Missing means no
    # identifiable input row for an existing DB key, not a request to delete it.
    missing=set(old_by)-set(mapped)-excluded_existing
    for key in sorted(missing,key=str):
        entry=old_by[key]
        findings.append(finding("missing","Posisi tidak tercakup. Nilai database dipertahankan.",entry))
    if not old or not mapped:
        findings.append(finding("empty","Tidak ada posisi existing yang valid dan cocok. Tidak ada data yang dapat dipublikasikan."))
    changes=[]
    matched=len(mapped)
    for key,r in mapped.items():
        old_r=old_by[key]
        before={col:Decimal(str(old_r[col])) for col in AMOUNTS}
        after={col:r[col] for col in AMOUNTS}
        if before!=after:
            changes.append(dict(budget_id=old_r["budget_id"],key=key,before=before,after=after,
                                entity=r["entity"],biro=r["biro"],ci=r["ci"]))
    totals_before={c:sum((Decimal(str(r[c])) for r in old),ZERO) for c in AMOUNTS}
    # Projected totals include unchanged and excluded existing rows.
    totals_after={c:sum((mapped[k][c] if k in mapped else Decimal(str(r[c]))
                         for k,r in old_by.items()),ZERO) for c in AMOUNTS}
    result=dict(findings=findings,notes=notes,counts=dict(counts,existing=len(old),matched=matched,
                changed=len(changes),unchanged=matched-len(changes),new=new_count,missing=len(missing),
                unmapped=unmapped,negative=negative_count,over_current=over_current_count,excluded_existing=len(excluded_existing)),
                before=totals_before,after=totals_after,changes=changes)
    return finalize(result)

def finalize(result):
    result["groups"]=summarize_findings(result["findings"])
    result["errors"]=[x["message"] for x in result["findings"] if FINDING_TYPES[x["kind"]][1]=="block"]
    result["partial"]=any(g["severity"]=="warn" for g in result["groups"])
    result["ready"]=not result["errors"] and result["counts"]["matched"]>0
    return result

def fingerprint(result):
    """Detect changed preview, including identities and values."""
    # Full snapshot digest is added by prepare.
    return result["fingerprint"]

def prepare(conn,blob,year,cutoff,lock=False):
    rows,issues,notes,counts=read_excel(blob,daily=True)
    with conn.cursor() as cur:
        if lock:
            # Conflicts with approval's SELECT FOR UPDATE and any writes; ordinary reads allowed.
            cur.execute("SET LOCAL lock_timeout = '10s'")
            cur.execute("SET LOCAL statement_timeout = '120s'")
            cur.execute("SET LOCAL idle_in_transaction_session_timeout = '60s'")
            cur.execute("LOCK TABLE public.budget_master IN EXCLUSIVE MODE")
            cur.execute("LOCK TABLE public.unit_entity,public.biro,public.funds_center,public.commitment_item,public.master_ci IN SHARE MODE")
        master=load_master(cur,year)
        if set(master[0]) != set(ACTIVE_ENTITIES):
            raise RefreshError("Target refresh harus memiliki enam Entity aktif SILOG-CLEAN.")
        if any(row["entity_id"] not in master[0].values() for row in master[5]):
            raise RefreshError("Terdapat posisi anggaran dengan Entity di luar master aktif.")
        result=compare(rows,issues,notes,counts,master,year)
        # A newer SILOG approval may not be contained in this SAP export.
        cur.execute("""SELECT COUNT(*) FROM public.approval_decision ad
            JOIN public.budget_request br ON br.request_id=ad.request_id
            JOIN public.budget_master bm ON bm.budget_id=br.budget_id
            WHERE bm.budget_year=%s AND ad.decision IN ('Approve','Open Budget','Approve with Reallocation')
              AND ad.decision_date>=%s""",(year,cutoff))
        late=cur.fetchone()[0]
        if late:
            result["findings"].append(finding("approval",f"{late} keputusan approval pada/setelah batas posisi data. Karena jam penarikan tidak diketahui, refresh tanggal yang sama diblokir. Gunakan data SAP terverifikasi dengan tanggal posisi yang lebih baru."))
            finalize(result)
        result["fingerprint"]=sha256(repr((DAILY_VALIDATION_MODE, tuple(sorted(m.items(),key=str) for m in master[:4]), sorted(master[4]), master[5], result["changes"], result["findings"], sha256(blob).hexdigest(), late)).encode()).hexdigest()
        return result

def apply(conn,blob,year,cutoff,expected):
    """Caller must use transaction and commit only after success."""
    if conn.autocommit:
        raise RefreshError("Bulk refresh memerlukan transaksi database aktif.")
    result=prepare(conn,blob,year,cutoff,lock=True)
    if not result["ready"] or fingerprint(result)!=expected:
        raise RefreshError("Data database/mapping berubah atau validasi gagal. Proses ulang file sebelum konfirmasi.")
    changes = result["changes"]
    if not changes:
        return 0
    ids = [row["budget_id"] for row in changes]
    if len(set(ids)) != len(ids):
        raise RefreshError("Budget ID duplikat. Seluruh update dibatalkan.")
    # One set-based UPDATE, with bound arrays and exact Decimal amounts.
    # No commit here: the caller owns the transaction, including all locks.
    arrays = tuple([row["after"][col] for row in changes] for col in AMOUNTS)
    with conn.cursor() as cur:
        cur.execute("""UPDATE public.budget_master AS bm
            SET current_budget = v.current_budget,
                consumable_budget = v.consumable_budget,
                consumed_budget = v.consumed_budget,
                available_amount = v.available_amount
            FROM unnest(%s::bigint[], %s::numeric[], %s::numeric[],
                        %s::numeric[], %s::numeric[])
                AS v(budget_id,current_budget,consumable_budget,consumed_budget,available_amount)
            WHERE bm.budget_id = v.budget_id AND bm.budget_year = %s
            RETURNING bm.budget_id""", (ids, *arrays, year))
        updated_ids = [row[0] for row in cur.fetchall()]
        if Counter(updated_ids) != Counter(ids):
            raise RefreshError("Posisi anggaran berubah. Seluruh update dibatalkan.")
    return len(updated_ids)
