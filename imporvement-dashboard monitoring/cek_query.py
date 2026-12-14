"""Cek detail query paling lambat (hanya membaca). Jalankan: python cek_query.py"""
import time
from database import get_db_connection

TABLES = ("budget_master", "budget_request", "budget_allocation", "biro", "unit_entity",
          "funds_center", "commitment_item", "users")
SLOW = """
WITH positions AS (
    SELECT bm.budget_id, bm.entity_id, bm.biro_id, bm.available_amount,
           bm.current_budget, bm.consumable_budget, bm.consumed_budget
    FROM public.budget_master bm
    WHERE bm.budget_year = %s
      AND (%s = 'all' OR bm.entity_id::text = %s)
      AND (%s = 'all' OR bm.biro_id::text = %s)
      AND (%s = 'all' OR bm.budget_scope = %s)
      AND (%s = 'all' OR bm.funds_center_id::text = %s)
      AND (%s = 'all' OR bm.commitment_item_id::text = %s)
), demand AS (
    SELECT br.budget_id, SUM(br.request_amount) AS pending
    FROM public.budget_request br
    JOIN positions p ON p.budget_id = br.budget_id
    WHERE br.request_status = 'Pending' AND br.mapping_status = 'Oke'
    GROUP BY br.budget_id
)
SELECT p.budget_id, p.entity_id, p.biro_id, ue.unit_entity, b.biro_name,
       p.available_amount, COALESCE(d.pending,0),
       GREATEST(COALESCE(d.pending,0)-p.available_amount,0),
       GREATEST(COALESCE(d.pending,0)-(p.current_budget-p.consumed_budget),0),
       p.consumable_budget, p.consumed_budget
FROM positions p LEFT JOIN demand d ON d.budget_id=p.budget_id
LEFT JOIN public.unit_entity ue ON ue.entity_id=p.entity_id
LEFT JOIN public.biro b ON b.biro_id=p.biro_id AND b.entity_id=p.entity_id
ORDER BY 8 DESC, p.budget_id
"""
P = (2026,) + ("all",) * 10

conn = get_db_connection()
with conn.cursor() as cur:
    print("=== Jumlah baris & index ===")
    for t in TABLES:
        cur.execute(f"SELECT COUNT(*) FROM public.{t}")
        n = cur.fetchone()[0]
        cur.execute("SELECT indexdef FROM pg_indexes WHERE schemaname='public' AND tablename=%s", (t,))
        idx = [r[0].split(" USING ")[1] for r in cur.fetchall()]
        print(f"{t:<20} {n:>8} baris   index: {', '.join(idx) or '-'}")
    print("\n=== Waktu query risiko (dipakai Ringkasan & Kinerja) ===")
    t0 = time.perf_counter(); cur.execute(SLOW, P); rows = cur.fetchall()
    print(f"{len(rows)} baris dalam {time.perf_counter()-t0:.2f} detik")
    print("\n=== Rencana eksekusi ===")
    cur.execute("EXPLAIN (ANALYZE, BUFFERS) " + SLOW, P)
    for r in cur.fetchall():
        print(r[0])
conn.close()
