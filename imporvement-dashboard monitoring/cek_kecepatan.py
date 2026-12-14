"""Cek kecepatan dashboard SILOG (hanya membaca, tidak mengubah data).
Jalankan dari folder proyek:  python cek_kecepatan.py
"""
import time
import app as silog
from database import get_db_connection

YEAR = 2026

def ukur(nama, fn):
    t = time.perf_counter()
    try:
        fn()
        status = "ok"
    except Exception as e:
        status = f"error: {e}"
    print(f"{nama:<42} {time.perf_counter() - t:7.2f} detik  {status}")

def koneksi_saja():
    c = get_db_connection()
    c.close()

def ping():
    c = get_db_connection()
    with c.cursor() as cur:
        t = time.perf_counter()
        for _ in range(5):
            cur.execute("SELECT 1"); cur.fetchone()
        print(f"{'  rata-rata 1 query kosong (round trip)':<42} {(time.perf_counter()-t)/5:7.2f} detik")
    c.close()

print("=== Jaringan ke Supabase ===")
ukur("Buka 1 koneksi baru", koneksi_saja)
ping()
print("\n=== Fungsi dashboard Approval ===")
ukur("Opsi filter", silog.get_approval_budget_options)
ukur("Data utama (get_approval_budget_data)", lambda: silog.get_approval_budget_data(YEAR))
ukur("Ringkasan eksekutif (overview)", lambda: silog.get_executive_overview(YEAR, "all", "all", include_trend=False))
ukur("Pergerakan untuk overview", lambda: silog.get_budget_overview_movement(YEAR, "all", "all", "all", "all", "all"))
ukur("Kinerja & Pengendalian", lambda: silog.get_budget_performance_control(YEAR))
ukur("Monitoring Pengajuan", lambda: silog.get_dashboard_approval_monitor(YEAR))
ukur("Pergerakan Anggaran", lambda: silog.get_budget_movement(YEAR))
