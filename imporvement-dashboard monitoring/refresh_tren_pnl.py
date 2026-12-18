"""SILOG Refresh Data Tren PnL Bulanan V1.
Membaca file Tren PnL SAP (file "000 Tren PnL ..." apa adanya, atau versi cleaning dengan
kolom GL Account | Nama GL Account | CE Grup | Kode CE Grup | Nama CE Grup | RKAPyy | REALyy),
membersihkan otomatis, lalu menyimpan ke tabel tren yang sudah ada:
  budget_trend_import / budget_trend_monthly / budget_trend_active_period.
Setiap upload = RKAP setahun (RKAP, FULL_YEAR) + realisasi Januari s.d. bulan terpilih
(REALIZATION, SELECTED_MONTH, satu import per bulan). Versi ACTIVE lama tahun itu diarsipkan.
Preview read-only; apply milik caller (transaksi baru, caller commit). Tidak mengubah budget_master.
"""
import argparse
import hashlib
import json
import os
import re
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, BadZipFile

from openpyxl import load_workbook

import refresh_budget_harian as r

VERSION = 'TREN_PNL_MONTHLY_V1'
MONTHS = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember']
# Sheet Entity di file SAP -> nama unit_entity di SILOG. Sheet konsolidasi diabaikan.
ENTITY_SHEETS = {'LOGISTIK': 'LOGISTIK', 'BUBI': 'BUBI', 'KPS': 'KANTOR PUSAT SILOG',
                 'KANTOR PUSAT SILOG': 'KANTOR PUSAT SILOG', 'VUBA': 'VUBA', 'VULS': 'VULS', 'IKN': 'IKN'}
# Biaya HPP/BUA/SELL (CS002–CS013). Pendapatan (CS001) dan pos luar usaha/pajak (CS014–CS018) tidak disimpan.
INCLUDED_CE = {f'CS{n:03d}' for n in range(2, 14)}
MAX_UPLOAD = 40 * 1024 * 1024
MAX_ROWS = 6000
MAX_COLS = 160
ZERO = Decimal('0.00')
CENT = Decimal('0.01')
LABEL = re.compile(r'^(TOTAL )?(RKAP|REAL)(\d{2})(?:-(\d{2}))?$')
RAW_HEAD = ('COA', 'NAMA GL', 'CC GRUP', 'KODE CE GRUP', 'NAMA CE GRUP')
CLEAN_HEAD = ('GL ACCOUNT', 'NAMA GL ACCOUNT', 'CE GRUP', 'KODE CE GRUP', 'NAMA CE GRUP')


class TrenError(r.RefreshError):
    pass


def text(v):
    return ' '.join(str(v or '').upper().split())


def amount(v):
    """Angka SAP; kosong atau '-' = 0. Dibulatkan ke 2 desimal (numeric(20,2))."""
    if v is None or isinstance(v, bool):
        return ZERO
    if isinstance(v, str):
        s = v.strip()
        if s in ('', '-'):
            return ZERO
        try:
            return r.money(s)
        except r.RefreshError as e:
            raise TrenError('Nominal tidak valid.') from e
    try:
        d = Decimal(str(v))
    except InvalidOperation as e:
        raise TrenError('Nominal tidak valid.') from e
    if not d.is_finite() or abs(d) >= Decimal('1e18'):
        raise TrenError('Nominal di luar batas.')
    return d.quantize(CENT, ROUND_HALF_UP)


def gl_code(v):
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, float):
        if v != int(v):
            return None
        v = int(v)
    s = str(v).strip()
    return s if re.fullmatch(r'\d{6,12}', s) else None


def finding(kind, message, severity, **kw):
    return dict(kind=kind, message=message, severity=severity, **kw)


def read_excel(blob, year):
    """Hasil: rows (dict per GL per Entity), findings, info."""
    if not blob or len(blob) > MAX_UPLOAD:
        raise TrenError('File kosong atau melebihi 40 MB.')
    try:
        with ZipFile(BytesIO(blob)) as z:
            if sum(i.file_size for i in z.infolist()) > 400 * 1024 * 1024 or len(z.infolist()) > 5000:
                raise TrenError('Struktur Excel terlalu besar.')
            if 'xl/vbaProject.bin' in z.namelist():
                raise TrenError('File bermakro tidak didukung.')
        wb = load_workbook(BytesIO(blob), read_only=True, data_only=True, keep_links=False)
    except (BadZipFile, OSError, KeyError, ValueError) as e:
        raise TrenError('File bukan workbook .xlsx yang valid.') from e
    yy = f'{year % 100:02d}'
    rows, findings, ignored, used = [], [], [], {}
    fmt = None
    try:
        for ws in wb.worksheets:
            entity = ENTITY_SHEETS.get(text(ws.title))
            if entity is None:
                ignored.append(ws.title)
                continue
            if entity in used.values():
                findings.append(finding('duplicate_sheet', f'Sheet {ws.title} duplikat untuk Entity {entity}.', 'block'))
                continue
            used[ws.title] = entity
            cols, head, start = None, None, None
            data = []
            ws.reset_dimensions()
            for n, values in enumerate(ws.iter_rows(max_col=MAX_COLS, values_only=True), 1):
                if n > MAX_ROWS:
                    raise TrenError(f'{ws.title}: jumlah baris melebihi batas.')
                labels = [text(v) for v in values]
                if cols is None:
                    found = {}
                    for i, lab in enumerate(labels):
                        m = LABEL.match(lab)
                        if m and m.group(3) == yy:
                            key = (m.group(2), 0 if m.group(1) else int(m.group(4) or 0))
                            found.setdefault(key, i)
                    if all((k, mth) in found for k in ('RKAP', 'REAL') for mth in range(1, 13)):
                        cols = found
                if head is None:
                    for names, kind in ((RAW_HEAD, 'mentah'), (CLEAN_HEAD, 'cleaning')):
                        if names[0] in labels and names[1] in labels:
                            idx = []
                            for h in names:
                                alt = ('CE GRUP',) if h == 'CC GRUP' else ()
                                pos = next((i for i, lab in enumerate(labels) if lab in (h,) + alt), None)
                                idx.append(pos)
                            if None not in idx:
                                head, start, fmt = idx, n, fmt or kind
                                ci_col = next((i for i, lab in enumerate(labels) if lab == 'COMMITMENT ITEM'), None)
                    if head is not None:
                        continue
                if head is None:
                    continue
                gl = gl_code(values[head[0]] if head[0] < len(values) else None)
                if gl is None:
                    continue
                data.append((n, gl, values))
            if cols is None:
                findings.append(finding('no_year', f'Sheet {ws.title}: kolom RKAP{yy}-01..12 dan REAL{yy}-01..12 tidak ditemukan.', 'block', entity=entity))
                continue
            if head is None:
                findings.append(finding('no_detail', f'Sheet {ws.title}: bagian rincian GL (kolom COA / GL Account) tidak ditemukan.', 'block', entity=entity))
                continue
            for n, gl, values in data:
                get = lambda i: values[i] if i is not None and i < len(values) else None
                try:
                    rkap = [amount(get(cols['RKAP', m])) for m in range(1, 13)]
                    real = [amount(get(cols['REAL', m])) for m in range(1, 13)]
                    tot_r, tot_a = amount(get(cols.get(('RKAP', 0)))), amount(get(cols.get(('REAL', 0))))
                except TrenError as e:
                    findings.append(finding('invalid', str(e), 'block', entity=entity, line=n, gl=gl))
                    continue
                row = dict(entity=entity, sheet=ws.title, line=n, gl=gl,
                           gl_name=str(get(head[1]) or '').strip() or None,
                           ce_grup=text(get(head[2])) or None, kode_ce=text(get(head[3])) or None,
                           nama_ce=str(get(head[4]) or '').strip() or None,
                           file_ci=gl_code(get(ci_col)) if head and ci_col is not None else None,
                           rkap=rkap, real=real)
                if cols.get(('RKAP', 0)) is not None and abs(sum(rkap) - tot_r) > 1:
                    findings.append(finding('total', f'TOTAL RKAP{yy} berbeda dari jumlah bulanan.', 'warn', entity=entity, line=n, gl=gl))
                if cols.get(('REAL', 0)) is not None and abs(sum(real) - tot_a) > 1:
                    findings.append(finding('total', f'TOTAL REAL{yy} berbeda dari jumlah bulanan.', 'warn', entity=entity, line=n, gl=gl))
                rows.append(row)
        if not used:
            raise TrenError('Tidak ada sheet Entity (LOGISTIK, BUBI, KPS, VUBA, VULS) di file.')
    finally:
        wb.close()
    return rows, findings, dict(format=fmt, sheets=used, ignored=ignored)


def load_master(cur):
    ents = {text(e): i for i, e in _fetch(cur, 'SELECT entity_id, unit_entity FROM public.unit_entity')}
    cis = {r.code(c): i for i, c in _fetch(cur, 'SELECT commitment_item_id, commitment_item_code FROM public.commitment_item')}
    ranges = []
    for lo, hi, t in _fetch(cur, 'SELECT from_gl_account, to_gl_account, target_commitment_item_id FROM public.master_ci'):
        lo, hi = r.code(lo), r.code(hi)
        if lo.isdigit() and hi.isdigit() and int(lo) <= int(hi):
            ranges.append((int(lo), int(hi), t))
    ranges.sort()
    return ents, cis, {v: k for k, v in cis.items()}, ranges


def _fetch(cur, sql, args=()):
    cur.execute(sql, args)
    return cur.fetchall()


def map_ci(gl, ranges):
    g = int(gl)
    for lo, hi, t in ranges:
        if lo > g:
            break
        if lo <= g <= hi:
            return t
    return None


def plan(rows, findings, info, master, year, upto):
    ents, cis, ci_code, ranges = master
    findings = list(findings)
    seen, records, excluded = set(), [], Counter()
    per_entity = defaultdict(lambda: dict(gl=0, rkap=ZERO, real=ZERO, unmapped=0))
    late = Counter()
    file_diff = 0
    for x in rows:
        e = ents.get(x['entity'])
        if e is None:
            findings.append(finding('entity', f"Entity {x['entity']} belum terdaftar di SILOG; sheet dilewati.", 'warn', entity=x['entity']))
            continue
        if x['kode_ce'] not in INCLUDED_CE:
            excluded[x['kode_ce'] or '(kosong)'] += 1
            continue
        key = (e, x['ce_grup'], x['gl'])
        if key in seen:
            findings.append(finding('duplicate', 'GL yang sama muncul dua kali pada CE Grup yang sama.', 'block', entity=x['entity'], line=x['line'], gl=x['gl']))
            continue
        seen.add(key)
        if not x['ce_grup']:
            findings.append(finding('invalid', 'CE Grup kosong.', 'block', entity=x['entity'], line=x['line'], gl=x['gl']))
            continue
        for m in range(upto + 1, 13):
            if x['real'][m - 1] != ZERO:
                late[m] += 1
        if not any(v != ZERO for v in x['rkap']) and not any(v != ZERO for v in x['real'][:upto]):
            continue
        ci = map_ci(x['gl'], ranges)
        if x['file_ci'] and ci is not None and ci_code.get(ci) != x['file_ci']:
            file_diff += 1
        d = per_entity[x['entity']]
        d['gl'] += 1
        d['rkap'] += sum(x['rkap'], ZERO)
        d['real'] += sum(x['real'][:upto], ZERO)
        if ci is None:
            d['unmapped'] += 1
        records.append(dict(entity=x['entity'], entity_id=e, gl=x['gl'], gl_name=x['gl_name'], ce_grup=x['ce_grup'],
                            kode_ce=x['kode_ce'], nama_ce=x['nama_ce'], ci_id=ci, ci_code=ci_code.get(ci),
                            status='MAPPED' if ci is not None else 'UNMAPPED', line=x['line'],
                            rkap=x['rkap'], real=x['real'][:upto]))
    unmapped = sum(1 for x in records if x['ci_id'] is None)
    if unmapped:
        findings.append(finding('unmapped', f'{unmapped} GL belum punya mapping ke Commitment Item (Master CI). Tetap disimpan tanpa CI.', 'warn'))
    if late:
        months = ', '.join(MONTHS[m - 1] for m in sorted(late))
        findings.append(finding('late', f'Ada realisasi di bulan setelah {MONTHS[upto-1]} ({months}). Bagian itu tidak disimpan; pilih bulan yang lebih akhir bila memang sudah tutup buku.', 'warn'))
    if file_diff:
        findings.append(finding('ci_diff', f'{file_diff} GL memiliki kolom Commitment Item di file yang berbeda dari Master CI di database; yang dipakai Master CI database.', 'warn'))
    if info['ignored']:
        findings.append(finding('ignored', 'Sheet tidak diproses: ' + ', '.join(info['ignored']) + '.', 'info'))
    if not records:
        findings.append(finding('empty', 'Tidak ada baris biaya HPP/BUA/SELL yang dapat disimpan.', 'block'))
    last_real = max((m for m in range(1, 13) for x in rows if x['kode_ce'] in INCLUDED_CE and x['real'][m - 1] != ZERO), default=0)
    rkap_rows = sum(1 for x in records for v in x['rkap'] if v != ZERO)
    real_rows = sum(1 for x in records for v in x['real'] if v != ZERO)
    totals = dict(rkap=sum((d['rkap'] for d in per_entity.values()), ZERO), real=sum((d['real'] for d in per_entity.values()), ZERO))
    errors = [x for x in findings if x['severity'] == 'block']
    return dict(records=records, findings=findings, errors=errors, per_entity=dict(per_entity), totals=totals,
                counts=dict(gl_rows=len(records), unmapped=unmapped, excluded=sum(excluded.values()), rkap_rows=rkap_rows,
                            real_rows=real_rows, last_real_month=last_real),
                excluded=dict(excluded), info=info)


def detect_upto(rows):
    """Bulan realisasi terakhir = bulan terakhir yang punya angka realisasi biaya (bukan 0 semua)."""
    return max((m for m in range(1, 13) for x in rows if x['kode_ce'] in INCLUDED_CE and x['real'][m - 1] != ZERO), default=0)


def normalize(year, upto=None):
    from datetime import datetime
    if not isinstance(year, int) or isinstance(year, bool) or not 2000 <= year <= 2100:
        raise TrenError('Tahun tidak valid.')
    if upto is None:
        return
    if not isinstance(upto, int) or isinstance(upto, bool) or not 1 <= upto <= 12:
        raise TrenError('Bulan realisasi tidak valid.')
    now = datetime.now(r.JAKARTA)
    if (year, upto) > (now.year, now.month):
        raise TrenError('Bulan realisasi tidak boleh di masa depan.')


def prepare(conn, blob, year, upto=None):
    """upto=None: bulan realisasi dideteksi otomatis dari file (bulan yang realisasinya 0 semua = belum ada)."""
    normalize(year)
    rows, findings, info = read_excel(blob, year)
    detected = detect_upto(rows)
    if upto is None:
        upto = detected
        if upto == 0:
            raise TrenError(f'Belum ada angka realisasi {year} di file. Tidak ada yang dapat disimpan.')
    normalize(year, upto)
    with conn.cursor() as cur:
        master = load_master(cur)
        active = current_status(cur, year)
    result = plan(rows, findings, info, master, year, upto)
    result.update(version=VERSION, year=year, upto=upto, detected_upto=detected, upto_name=MONTHS[upto - 1], active=active,
                  file_sha256=hashlib.sha256(blob).hexdigest())
    result['blocking_count'] = len(result['errors'])
    result['ready'] = not result['errors'] and bool(result['records'])
    key = [VERSION, year, upto, result['file_sha256'], sorted(master[0].items()), sorted(master[1].items()), master[3],
           [[x['entity_id'], x['gl'], x['ce_grup'], x['ci_id'], [str(v) for v in x['rkap']], [str(v) for v in x['real']]] for x in result['records']]]
    result['fingerprint'] = hashlib.sha256(json.dumps(key, default=str).encode()).hexdigest()
    return result


def current_status(cur, year):
    """Status per bulan: realisasi aktif (pointer) dan RKAP aktif terbaru."""
    # Bulan dianggap ada hanya bila realisasi aktifnya berisi angka (bukan 0 semua).
    cur.execute("""SELECT ap.month, ti.trend_import_id, ti.update_type, ti.uploaded_at, ti.filename,
          (SELECT COUNT(*) FROM public.budget_trend_monthly tm WHERE tm.trend_import_id=ap.trend_import_id
             AND tm.fiscal_year=ap.fiscal_year AND tm.month=ap.month AND tm.realization_amount<>0) AS filled
        FROM public.budget_trend_active_period ap JOIN public.budget_trend_import ti ON ti.trend_import_id=ap.trend_import_id
        WHERE ap.fiscal_year=%s ORDER BY ap.month""", (year,))
    months = {m: dict(import_id=i, type=t, uploaded_at=u.isoformat() if u else None, filename=f) for m, i, t, u, f, filled in cur.fetchall()
              if t in ('REALIZATION', 'BOTH') and filled}
    cur.execute("""SELECT trend_import_id, uploaded_at, filename FROM public.budget_trend_import
        WHERE fiscal_year=%s AND status='ACTIVE' AND update_type IN ('RKAP','BOTH') AND update_scope='FULL_YEAR'
        ORDER BY version_number DESC LIMIT 1""", (year,))
    rk = cur.fetchone()
    return dict(months=months, rkap=dict(import_id=rk[0], uploaded_at=rk[1].isoformat() if rk[1] else None, filename=rk[2]) if rk else None)


def apply(conn, blob, year, upto, expected, user_id=None, filename=None):
    """RKAP FULL_YEAR + REALIZATION per bulan 1..upto; arsipkan versi lama; set pointer bulan."""
    from psycopg2.extras import execute_values, Json
    if conn.autocommit:
        raise TrenError('Gunakan transaksi baru, non-autocommit.')
    with conn.cursor() as cur:
        cur.execute("SET LOCAL lock_timeout = '10s'")
        cur.execute("SET LOCAL statement_timeout = '120s'")
        cur.execute('LOCK TABLE public.budget_trend_import, public.budget_trend_active_period, public.budget_trend_monthly IN SHARE ROW EXCLUSIVE MODE')
        cur.execute('LOCK TABLE public.unit_entity, public.commitment_item, public.master_ci IN SHARE MODE')
    rep = prepare(conn, blob, year, upto)
    if not rep['ready'] or rep['fingerprint'] != expected:
        raise TrenError('Preview berubah atau terdapat blocking error. Proses ulang preview.')
    summary = json.loads(json.dumps(dict(counts=rep['counts'], totals=rep['totals'], excluded=rep['excluded'],
                                         findings=[dict(kind=x['kind'], message=x['message']) for x in rep['findings'] if x['severity'] != 'info'][:50],
                                         per_entity=rep['per_entity'], upto=upto), default=str))
    cols = ('trend_import_id', 'entity_id', 'gl_account', 'gl_account_name', 'commitment_item_id', 'fiscal_year', 'month',
            'rkap_amount', 'realization_amount', 'ce_grup', 'kode_ce_grup', 'nama_ce_grup', 'source_commitment_item_code',
            'mapping_status', 'source_row_number')
    sql_rows = 'INSERT INTO public.budget_trend_monthly (' + ','.join(cols) + ') VALUES %s'
    with conn.cursor() as cur:
        # Data awal diisi dengan ID eksplisit, sehingga sequence identity bisa tertinggal.
        # Selaraskan dulu agar INSERT baru tidak bentrok dengan ID yang sudah ada.
        for table, col in (('budget_trend_import', 'trend_import_id'), ('budget_trend_monthly', 'trend_monthly_id'),
                           ('budget_trend_active_period', 'active_period_id')):
            cur.execute(f"""SELECT setval(pg_get_serial_sequence('public.{table}', '{col}'),
                              GREATEST((SELECT COALESCE(MAX({col}), 0) FROM public.{table}), 1),
                              (SELECT COUNT(*) > 0 FROM public.{table}))""")
        cur.execute("UPDATE public.budget_trend_import SET status='ARCHIVED' WHERE fiscal_year=%s AND status='ACTIVE'", (year,))
        archived = cur.rowcount
        cur.execute('SELECT COALESCE(MAX(version_number),0) FROM public.budget_trend_import')
        version = cur.fetchone()[0]

        def new_import(kind, scope, month, note):
            nonlocal version
            version += 1
            cur.execute("""INSERT INTO public.budget_trend_import (fiscal_year, reporting_month, update_type, update_scope,
                  version_number, filename, notes, uploaded_by, status, validation_summary)
                VALUES (%s,%s,%s,%s,%s,%s,%s,%s,'ACTIVE',%s) RETURNING trend_import_id""",
                        (year, month, kind, scope, version, filename, note, user_id, Json(summary)))
            return cur.fetchone()[0]

        def base(x, iid, m, rk, re_):
            return (iid, x['entity_id'], x['gl'], x['gl_name'], x['ci_id'], year, m, rk, re_, x['ce_grup'], x['kode_ce'],
                    x['nama_ce'], x['ci_code'], x['status'], x['line'])

        expected_rows, written = 0, 0
        rkap_id = new_import('RKAP', 'FULL_YEAR', None, f'RKAP {year} dari upload Tren PnL (realisasi s.d. {MONTHS[upto-1]})')
        vals = [base(x, rkap_id, m, x['rkap'][m - 1], ZERO) for x in rep['records'] for m in range(1, 13) if x['rkap'][m - 1] != ZERO]
        execute_values(cur, sql_rows, vals, page_size=1000)
        expected_rows += len(vals)
        pointers = []
        for m in range(1, upto + 1):
            iid = new_import('REALIZATION', 'SELECTED_MONTH', m, f'Realisasi {MONTHS[m-1]} {year} dari upload Tren PnL')
            vals = [base(x, iid, m, ZERO, x['real'][m - 1]) for x in rep['records'] if x['real'][m - 1] != ZERO]
            if vals:
                execute_values(cur, sql_rows, vals, page_size=1000)
            expected_rows += len(vals)
            pointers.append((year, m, iid, user_id))
        cur.execute('DELETE FROM public.budget_trend_active_period WHERE fiscal_year=%s', (year,))
        execute_values(cur, 'INSERT INTO public.budget_trend_active_period (fiscal_year, month, trend_import_id, activated_by) VALUES %s', pointers)
        cur.execute("""SELECT COUNT(*), COALESCE(SUM(tm.rkap_amount),0), COALESCE(SUM(tm.realization_amount),0)
            FROM public.budget_trend_monthly tm JOIN public.budget_trend_import ti ON ti.trend_import_id=tm.trend_import_id
            WHERE ti.fiscal_year=%s AND ti.status='ACTIVE'""", (year,))
        written, s_rkap, s_real = cur.fetchone()
        if written != expected_rows or s_rkap != rep['totals']['rkap'] or s_real != rep['totals']['real']:
            raise TrenError('Rekonsiliasi jumlah baris atau nominal tren gagal.')
    return dict(rows=written, months=upto, archived=archived, rkap_import=rkap_id)


def main():
    import psycopg2
    from dotenv import load_dotenv
    a = argparse.ArgumentParser(description=__doc__)
    a.add_argument('mode', choices=['preview', 'clean']); a.add_argument('excel', type=Path)
    a.add_argument('--year', type=int, required=True); a.add_argument('--upto', type=int, default=None)
    a.add_argument('--report', type=Path, default=Path('tren_preview.json'))
    args = a.parse_args(); os.umask(0o077)
    blob = args.excel.read_bytes()
    if args.mode == 'clean':  # tanpa database, hanya hasil pembersihan
        rows, findings, info = read_excel(blob, args.year)
        print(json.dumps(dict(info=info, rows=len(rows), findings=findings[:20]), default=str, indent=2))
        return
    load_dotenv('.env', override=True)
    conn = psycopg2.connect(os.environ['DATABASE_URL'], connect_timeout=15)
    try:
        conn.set_session(readonly=True, isolation_level='REPEATABLE READ')
        rep = prepare(conn, blob, args.year, args.upto)
        args.report.write_text(json.dumps({k: v for k, v in rep.items() if k != 'records'} | dict(records_sample=rep['records'][:30]),
                                          default=str, ensure_ascii=False, indent=2), encoding='utf-8')
        print(json.dumps({k: rep[k] for k in ('version', 'year', 'upto', 'counts', 'totals', 'excluded', 'blocking_count', 'ready', 'active')},
                         default=str, ensure_ascii=False, indent=2))
        print('Report:', args.report)
    finally:
        conn.rollback(); conn.close()


if __name__ == '__main__':
    main()
