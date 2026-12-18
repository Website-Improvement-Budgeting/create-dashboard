"""SILOG Snapshot Budget Bulanan V1.
Menyimpan posisi SAP NRM akhir bulan ke tabel terpisah (budget_snapshot_batch /
budget_snapshot_monthly). Tidak pernah mengubah budget_master.
Format file sama dengan Refresh Budget Harian. Preview read-only; apply milik caller
(transaksi READ COMMITTED baru, caller yang commit).
"""
import argparse
import calendar
import hashlib
import json
import os
from collections import Counter
from datetime import datetime
from pathlib import Path

import refresh_budget_harian as r
import budget_position_manager as p

VERSION = 'BUDGET_SNAPSHOT_MONTHLY_V1'
TABLES = ('budget_snapshot_batch', 'budget_snapshot_monthly')
MONTHS = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember']


class SnapshotError(r.RefreshError):
    pass


def month_end(year, month):
    return calendar.monthrange(year, month)[1]


def normalize(year, month, cutoff):
    if not isinstance(year, int) or isinstance(year, bool) or not 2000 <= year <= 2100:
        raise SnapshotError('Tahun tidak valid.')
    if not isinstance(month, int) or isinstance(month, bool) or not 1 <= month <= 12:
        raise SnapshotError('Bulan tidak valid.')
    if isinstance(cutoff, str):
        cutoff = r.parse_cutoff(cutoff, year)
    if not isinstance(cutoff, datetime) or cutoff.tzinfo is None:
        raise SnapshotError('Tanggal posisi data tidak valid.')
    cutoff = cutoff.astimezone(r.JAKARTA)
    if cutoff > datetime.now(r.JAKARTA):
        raise SnapshotError('Tanggal posisi data tidak boleh di masa depan.')
    if (cutoff.year, cutoff.month) != (year, month):
        raise SnapshotError(f'Tanggal posisi data harus di bulan {MONTHS[month-1]} {year}.')
    return cutoff


def tables_ready(cur):
    cur.execute('SELECT ' + ','.join(f"to_regclass('public.{t}') IS NOT NULL" for t in TABLES))
    return all(cur.fetchone())


def plan(rows, issues, notes, counts, master, year, month, cutoff):
    ents, biros, fcs, cis, _, old = master
    old_by = {r.budget_key(x): x['budget_id'] for x in old}
    findings = [x for x in issues if x['kind'] != 'sheets']
    missing_sheets = [x for x in issues if x['kind'] == 'sheets']
    if missing_sheets:
        findings.append(r.finding('sheets', 'Sheet Entity tidak diunggah: ' + ', '.join(x['entity'] for x in missing_sheets) + '. Snapshot bulan ini tidak memuat Entity tersebut.'))
    records, seen = [], set()
    stats = Counter()
    for row in rows:
        raw = (row['entity'], row['biro'], row['fc'], row['ci'])
        if raw in seen:
            findings.append(r.finding('duplicate', 'Posisi yang sama muncul lebih dari sekali di Excel.', row))
            continue
        seen.add(raw)
        e = ents.get(row['entity'])
        b = biros.get((e, row['biro']))
        f = fcs.get(row['fc']) if row['fc'] else None
        c = cis.get(row['ci'])
        status = []
        if b is None: status.append('BIRO')
        if row['fc'] and f is None: status.append('FC')
        if c is None: status.append('CI')
        scope = 'FC_CI' if row['fc'] else 'CI_ONLY'
        budget_id = None
        if not status:
            budget_id = old_by.get((year, e, b, f, c, scope))
        mapping_status = 'OK' if not status else 'TANPA_' + '_'.join(status)
        if status:
            stats['unmapped'] += 1
            findings.append(r.finding('mapping', 'Belum terdaftar di master: ' + ', '.join(status) + '. Tetap disimpan dengan kode asli SAP.', row))
        if row.get('excluded_negative'): stats['negative'] += 1
        if row.get('excluded_over_current'): stats['over_current'] += 1
        if budget_id is None: stats['no_budget_position'] += 1
        records.append(dict(entity=row['entity'], entity_id=e, biro_id=b, funds_center_id=f, commitment_item_id=c,
                            budget_scope=scope, budget_id=budget_id, biro_code=row['biro'], funds_center_code=row['fc'],
                            commitment_item_code=row['ci'], mapping_status=mapping_status, line=row['line'],
                            **{k: row[k] for k in r.AMOUNTS}))
    if not records:
        findings.append(r.finding('empty', 'Tidak ada rincian anggaran yang dapat disimpan.'))
    if cutoff.day != month_end(year, month):
        notes = list(notes) + [f'Tanggal posisi {cutoff:%d/%m/%Y} bukan akhir bulan ({month_end(year, month)}/{month:02d}/{year}).']
    totals = {k: sum((x[k] for x in records), r.ZERO) for k in r.AMOUNTS}
    per_entity = {}
    for x in records:
        d = per_entity.setdefault(x['entity'], dict(rows=0, **{k: r.ZERO for k in r.AMOUNTS}))
        d['rows'] += 1
        for k in r.AMOUNTS:
            d[k] += x[k]
    errors = [x for x in findings if r.FINDING_TYPES[x['kind']][1] == 'block']
    return dict(records=records, findings=findings, errors=errors, notes=notes, totals=totals, per_entity=per_entity,
                counts=dict(counts, rows=len(records), mapped=len(records) - stats['unmapped'], **stats))


def prepare(conn, blob, year, month, cutoff):
    cutoff = normalize(year, month, cutoff)
    rows, issues, notes, counts = r.read_excel(p.budget_blob(blob), daily=True)
    with conn.cursor() as cur:
        master = r.load_master(cur, year)
        ready_tables = tables_ready(cur)
        active = None
        if ready_tables:
            cur.execute("""SELECT snapshot_batch_id, version_number, position_date, row_count, uploaded_at
                FROM public.budget_snapshot_batch WHERE fiscal_year=%s AND month=%s AND status='ACTIVE'""", (year, month))
            a = cur.fetchone()
            if a:
                active = dict(batch_id=a[0], version=a[1], position_date=a[2].isoformat(), rows=a[3], uploaded_at=a[4].isoformat())
    result = plan(rows, issues, notes, counts, master, year, month, cutoff)
    if not ready_tables:
        result['errors'].append(r.finding('invalid', 'Tabel snapshot belum dibuat di database. Jalankan sql/buat_tabel_snapshot_bulanan.sql terlebih dahulu.'))
    result.update(version=VERSION, year=year, month=month, month_name=MONTHS[month-1], cutoff=cutoff.isoformat(),
                  active=active, file_sha256=hashlib.sha256(blob).hexdigest(), tables_ready=ready_tables)
    result['blocking_count'] = len(result['errors'])
    result['ready'] = not result['errors'] and bool(result['records'])
    result['groups'] = r.summarize_findings(result['findings'])
    key = [VERSION, year, month, result['cutoff'], result['file_sha256'],
           [sorted(m.items(), key=str) for m in master[:4]], [sorted(x.items()) for x in result['records']]]
    result['fingerprint'] = hashlib.sha256(json.dumps(key, default=str, ensure_ascii=False).encode()).hexdigest()
    return result


def apply(conn, blob, year, month, cutoff, expected, user_id=None, filename=None):
    """Simpan snapshot sebagai versi baru dan arsipkan versi ACTIVE sebelumnya.
    Tidak commit; caller commit hanya bila berhasil, rollback bila gagal."""
    from psycopg2.extras import execute_values, Json
    if conn.autocommit:
        raise SnapshotError('Gunakan transaksi baru, non-autocommit.')
    cutoff = normalize(year, month, cutoff)
    with conn.cursor() as cur:
        cur.execute("SET LOCAL lock_timeout = '10s'")
        cur.execute("SET LOCAL statement_timeout = '120s'")
        if not tables_ready(cur):
            raise SnapshotError('Tabel snapshot belum dibuat di database.')
        cur.execute('LOCK TABLE public.budget_snapshot_batch IN SHARE ROW EXCLUSIVE MODE')
        cur.execute('LOCK TABLE public.unit_entity,public.biro,public.funds_center,public.commitment_item IN SHARE MODE')
    report = prepare(conn, blob, year, month, cutoff)
    if not report['ready'] or report['fingerprint'] != expected:
        raise SnapshotError('Preview berubah atau terdapat blocking error. Proses ulang preview.')
    with conn.cursor() as cur:
        cur.execute('SELECT COALESCE(MAX(version_number),0)+1 FROM public.budget_snapshot_batch WHERE fiscal_year=%s AND month=%s', (year, month))
        version = cur.fetchone()[0]
        cur.execute("UPDATE public.budget_snapshot_batch SET status='ARCHIVED' WHERE fiscal_year=%s AND month=%s AND status='ACTIVE'", (year, month))
        archived = cur.rowcount
        t = report['totals']
        summary = dict(counts=report['counts'], groups=[dict(kind=g['kind'], count=g['count']) for g in report['groups']], notes=report['notes'][:50])
        cur.execute("""INSERT INTO public.budget_snapshot_batch (fiscal_year,month,position_date,version_number,status,filename,
              file_sha256,row_count,total_current_budget,total_consumable_budget,total_consumed_budget,total_available_amount,
              validation_summary,uploaded_by) VALUES (%s,%s,%s,%s,'ACTIVE',%s,%s,%s,%s,%s,%s,%s,%s,%s) RETURNING snapshot_batch_id""",
                    (year, month, cutoff.date(), version, filename, report['file_sha256'], len(report['records']),
                     t['current_budget'], t['consumable_budget'], t['consumed_budget'], t['available_amount'],
                     Json(json.loads(json.dumps(summary, default=str))), user_id))
        batch_id = cur.fetchone()[0]
        cols = ('snapshot_batch_id', 'fiscal_year', 'month', 'entity_id', 'biro_id', 'funds_center_id', 'commitment_item_id',
                'budget_scope', 'budget_id', 'biro_code', 'funds_center_code', 'commitment_item_code') + r.AMOUNTS + \
               ('mapping_status', 'source_sheet', 'source_row_number')
        values = [(batch_id, year, month, x['entity_id'], x['biro_id'], x['funds_center_id'], x['commitment_item_id'],
                   x['budget_scope'], x['budget_id'], x['biro_code'], x['funds_center_code'], x['commitment_item_code'])
                  + tuple(x[k] for k in r.AMOUNTS) + (x['mapping_status'], x['entity'], x['line']) for x in report['records']]
        execute_values(cur, 'INSERT INTO public.budget_snapshot_monthly (' + ','.join(cols) + ') VALUES %s', values, page_size=500)
        cur.execute('SELECT COUNT(*),' + ','.join(f'COALESCE(SUM({k}),0)' for k in r.AMOUNTS) +
                    ' FROM public.budget_snapshot_monthly WHERE snapshot_batch_id=%s', (batch_id,))
        check = cur.fetchone()
        if check[0] != len(values) or any(check[i+1] != t[k] for i, k in enumerate(r.AMOUNTS)):
            raise SnapshotError('Rekonsiliasi jumlah baris atau nominal snapshot gagal.')
    return dict(batch_id=batch_id, version=version, rows=len(values), archived=archived)


def list_snapshots(cur, year):
    """Versi ACTIVE per bulan untuk tahun tertentu; [] bila tabel belum ada."""
    if not tables_ready(cur):
        return None
    cur.execute("""SELECT month, version_number, position_date, row_count, total_current_budget, total_consumed_budget,
          total_available_amount, filename, uploaded_at,
          (SELECT COUNT(*) FROM public.budget_snapshot_batch x WHERE x.fiscal_year=b.fiscal_year AND x.month=b.month) AS versions
        FROM public.budget_snapshot_batch b WHERE fiscal_year=%s AND status='ACTIVE' ORDER BY month""", (year,))
    names = [d[0] for d in cur.description]
    return [dict(zip(names, x), month_name=MONTHS[x[0]-1]) for x in cur.fetchall()]


def main():
    import psycopg2
    from dotenv import load_dotenv
    a = argparse.ArgumentParser(description=__doc__)
    a.add_argument('mode', choices=['preview']); a.add_argument('excel', type=Path)
    a.add_argument('--year', type=int, required=True); a.add_argument('--month', type=int, required=True)
    a.add_argument('--cutoff', required=True); a.add_argument('--report', type=Path, default=Path('snapshot_preview.json'))
    args = a.parse_args(); load_dotenv('.env', override=True); os.umask(0o077)
    conn = psycopg2.connect(os.environ['DATABASE_URL'], connect_timeout=15)
    try:
        conn.set_session(readonly=True, isolation_level='REPEATABLE READ')
        rep = prepare(conn, args.excel.read_bytes(), args.year, args.month, args.cutoff)
        args.report.write_text(json.dumps({k: v for k, v in rep.items() if k != 'records'} | dict(records_sample=rep['records'][:50]),
                                          default=str, ensure_ascii=False, indent=2), encoding='utf-8')
        print(json.dumps({k: rep[k] for k in ('version', 'year', 'month', 'cutoff', 'counts', 'totals', 'blocking_count', 'ready', 'tables_ready', 'active')},
                         default=str, ensure_ascii=False, indent=2))
        print('Report:', args.report)
    finally:
        conn.rollback(); conn.close()


if __name__ == '__main__':
    main()
